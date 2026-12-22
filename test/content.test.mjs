import { test } from 'node:test';
import assert from 'node:assert/strict';
import { WordprocessingMLPackage, OpcPackage, Paragraph, Range, wml as parseWml, textOf, find, ZipPartStore } from '../dist/index.mjs';
import * as el from '@docx4j/generated-objects-ts/el/org_docx4j_wml';
import { fixture, plain } from './helpers.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

test('body: insertParagraph, text, paragraphs, docx4j aliases, round trip', async () => {
  const pkg = await WordprocessingMLPackage.createPackage({ pageSize: 'A4' });
  const body = pkg.body;
  const p1 = body.insertParagraph('Hello World', 'End');
  assert.ok(p1 instanceof Paragraph);
  assert.equal(p1.text, 'Hello World');
  assert.equal(p1.style, 'Normal');
  const p0 = body.insertParagraph('Title', 'Start');
  p0.styleBuiltIn = 'Heading 1';
  assert.equal(p0.styleId, 'Heading1');
  assert.equal(p0.style, 'Heading 1');
  assert.equal(p0.styleBuiltIn, 'Heading1');
  assert.equal(p1.styleBuiltIn, 'Normal');
  body.addStyledParagraphOfText('Heading2', 'Sub');
  body.addParagraphOfText('Tab\there');
  assert.deepEqual(body.paragraphs.map((p) => p.text), ['Title', 'Hello World', 'Sub', 'Tab\there']);
  // Office JS's body.text: each paragraph's mark \r, the last left out (check 48; CR-012 phase 4)
  assert.equal(body.text, 'Title\rHello World\rSub\rTab\there');
  assert.equal(body.paragraphs[3].p.content[0].value.content.length, 3, 'tab became w:tab');
  // PARENT is linked on inserted content
  assert.equal(p1.p.PARENT, pkg.getMainDocumentPart().contents.body);
  assert.equal(p1.p.content[0].value.PARENT, p1.p);
  const back = await WordprocessingMLPackage.load(await pkg.save());
  const b2 = await back.getBody();
  assert.deepEqual(b2.paragraphs.map((p) => [p.text, p.styleId]), [['Title', 'Heading1'], ['Hello World', 'Normal'], ['Sub', 'Heading2'], ['Tab\there', 'Normal']]);
  assert.equal(b2.paragraphs[3].text, 'Tab\there');
});

test('paragraph: insertText, insertParagraph, delete, alignment, indents, outline level', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const p = body.insertParagraph('middle', 'End');
  p.insertText('start ', 'Start');
  p.insertText(' end', 'End');
  assert.equal(p.text, 'start middle end');
  assert.equal(p.runs.length, 1, 'text extends the existing run');
  const r = p.insertText('replaced', 'Replace');
  assert.ok(r instanceof Range);
  assert.equal(p.text, 'replaced');
  assert.equal(r.text, 'replaced');
  const before = p.insertParagraph('before', 'Before');
  const after = p.insertParagraph('after', 'After');
  assert.deepEqual(body.paragraphs.map((q) => q.text), ['before', 'replaced', 'after']);
  assert.equal(before.index, 0);
  p.delete();
  assert.deepEqual(body.paragraphs.map((q) => q.text), ['before', 'after']);
  after.alignment = 'Centered';
  assert.equal(after.alignment, 'Centered');
  assert.equal(after.p.pPr.jc.val, 'center');
  after.leftIndent = 36;
  after.firstLineIndent = -18;
  after.spaceAfter = 6;
  assert.equal(after.p.pPr.ind.left, 720);
  assert.equal(after.p.pPr.ind.hanging, 360);
  assert.equal(after.firstLineIndent, -18);
  assert.equal(after.p.pPr.spacing.after, 120);
  assert.equal(after.spaceAfter, 6);
  after.outlineLevel = 2;
  assert.equal(after.p.pPr.outlineLvl.val, 1);
  assert.equal(before.outlineLevel, 10);
  before.text = 'set text';
  assert.equal(before.text, 'set text');
  // CR-001 Phase B step 2: reads are effective, and an absent w:jc resolves to Left as in Word
  assert.equal(before.alignment, 'Left');
  assert.equal(before.formatting({ direct: true }).alignment, 'Unknown', 'the direct read still says nothing is stated');
  assert.equal(after.formatting({ direct: true }).alignment, 'Centered');
});

test('font: reads direct formatting, writes to runs, splits runs for a range', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const p = pkg.body.insertParagraph('plain bold plain', 'End');
  const [range] = p.search('bold');
  range.font.bold = true;
  range.font.italic = true;
  range.font.size = 14;
  range.font.color = '#FF0000';
  range.font.highlightColor = 'yellow';
  range.font.underline = 'Single';
  assert.equal(p.runs.length, 3, 'run split at both ends');
  assert.equal(p.text, 'plain bold plain');
  const bold = p.runs[1].value;
  assert.deepEqual(Object.keys(bold.rPr).filter((k) => k !== 'TYPE_NAME').sort(), ['b', 'bCs', 'color', 'highlight', 'i', 'iCs', 'sz', 'szCs', 'u']);
  assert.equal(bold.rPr.sz.val, 28);
  assert.equal(bold.rPr.color.val, 'FF0000');
  assert.equal(bold.rPr.highlight.val, 'yellow');
  assert.equal(range.font.bold, true);
  assert.equal(range.font.size, 14);
  assert.equal(range.font.color, '#FF0000');
  assert.equal(range.font.highlightColor, '#FFFF00');
  assert.equal(range.font.underline, 'Single');
  assert.equal(p.runs[0].value.rPr, undefined, 'other runs untouched');
  // the paragraph's runs differ: null, '' or Mixed, as Office JS reads them (CR-002 section 59, checks 52 and 53)
  assert.deepEqual([p.font.bold, p.font.italic, p.font.size, p.font.color, p.font.highlightColor, p.font.underline], [null, null, null, '', '', 'Mixed']);
  await pkg.getMainDocumentPart().getRunFontSelector();
  assert.equal(p.font.name, 'Aptos', 'where they agree, their value');
  assert.equal(p.getFont({ direct: true }).bold, null, 'the direct view reads the same way');
  p.font.name = 'Arial';
  assert.ok(p.runs.every((r) => r.value.rFonts === undefined && r.value.rPr.rFonts.ascii === 'Arial'));
  range.font.bold = false;
  assert.equal(bold.rPr.b, undefined);
  const xml = await p.getXml();
  assert.ok(xml.includes('<w:i/>'));
  // saved text survives the split
  const back = await WordprocessingMLPackage.load(await pkg.save());
  assert.equal((await back.getBody()).paragraphs[0].text, 'plain bold plain');
});

test('font reads as Office JS: an automatic colour #000000, an empty paragraph its mark, the text of Word\'s default view (CR-002 section 59)', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  const [plain, auto, heading, mixed] = await body.insertXml([
    '<w:p><w:r><w:t>plain</w:t></w:r></w:p>',
    '<w:p><w:r><w:rPr><w:color w:val="auto"/></w:rPr><w:t>auto</w:t></w:r></w:p>',
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:b w:val="0"/></w:rPr></w:pPr></w:p>',
    '<w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r><w:del w:id="1" w:author="a"><w:r><w:rPr><w:b/></w:rPr><w:delText>gone</w:delText></w:r></w:del></w:p>',
  ].join(''), 'End');
  // no colour anywhere, and w:val="auto": #000000, as check 53 reads every run with no colour; the direct view says what is written
  assert.deepEqual([plain.font.color, auto.font.color], ['#000000', '#000000']);
  assert.deepEqual([plain.getFont({ direct: true }).color, auto.getFont({ direct: true }).color], ['', 'auto']);
  // a paragraph with no text reads its mark's w:rPr, over its style's bold (check 52, case 60), its whole range too
  await pkg.styles.ensure(['Heading1']);
  assert.equal(heading.font.bold, false);
  assert.equal(heading.getRange('Whole').font.bold, false);
  assert.equal(heading.getRange('Start').font.bold, true, 'a collapsed range reads the style, as before');
  // the deleted bold run isn't in Paragraph.text, so it isn't read: one run, not bold
  assert.equal(mixed.text, 'kept ');
  assert.equal(mixed.font.bold, false);
});

test('search and replace across runs, options, wildcards', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const p = body.insertParagraph('The quick brown fox jumps over the lazy dog', 'End');
  p.search('quick')[0].font.bold = true;   // splits runs: 'The ' | 'quick' | ' brown fox...'
  assert.equal(p.runs.length, 3);
  const across = p.search('quick brown');
  assert.equal(across.length, 1, 'match spanning two runs');
  assert.equal(across[0].text, 'quick brown');
  across[0].insertText('slow red', 'Replace');
  assert.equal(p.text, 'The slow red fox jumps over the lazy dog');
  assert.equal(p.runs[1].value.rPr.b !== undefined, true, 'replacement keeps the first run formatting');
  assert.deepEqual(body.search('the').map((r) => r.text), ['The', 'the']);
  assert.deepEqual(body.search('the', { matchCase: true }).map((r) => r.text), ['the']);
  assert.deepEqual(body.search('fox', { matchWholeWord: true }).length, 1);
  assert.deepEqual(body.search('ox', { matchWholeWord: true }).length, 0);
  assert.deepEqual(body.search('<s*d>', { matchWildcards: true }).map((r) => r.text), ['slow red']);
  for (const r of body.search('dog')) r.insertText('cat', 'Replace');
  assert.equal(p.text, 'The slow red fox jumps over the lazy cat');
  // delete a range and insert around it
  const [lazy] = p.search(' lazy');
  lazy.delete();
  assert.equal(p.text, 'The slow red fox jumps over the cat');
  const [cat] = p.search('cat');
  cat.insertText('big ', 'Before');
  cat.insertText('!', 'After');
  assert.equal(p.text, 'The slow red fox jumps over the big cat!');
  assert.equal(cat.text, 'cat');
});

test('insertXml and insertElement: fragments, targets, validation, PARENT', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const a = body.insertParagraph('A', 'End');
  const inserted = await body.insertXml('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>From XML</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>', 'After', a);
  assert.equal(inserted.length, 2);
  assert.ok(inserted[0] instanceof Paragraph);
  assert.equal(inserted[0].styleId, 'Heading1');
  assert.equal(inserted[0].p.PARENT, pkg.getMainDocumentPart().contents.body);
  assert.equal(body.tables.length, 1);
  assert.deepEqual(body.paragraphs.map((p) => p.text), ['A', 'From XML', 'cell']);
  // a run-level fragment is rejected by insertElement, and the message says why
  const [run] = await parseWml('<w:r><w:t>x</w:t></w:r>');
  assert.equal(run.name.localPart, 'r');
  assert.throws(() => body.insertElement(run, 'End'), /cannot hold r \(org_docx4j_wml\.R\)/);
  // el-built content through addObject
  body.addObject(el.p({ content: [el.r({ content: [el.t({ value: 'from el' })] })] }));
  assert.equal(body.paragraphs.at(-1).text, 'from el');
  assert.equal(body.paragraphs.at(-1).p.PARENT, pkg.getMainDocumentPart().contents.body);
  // insert before by address
  body.insertElement(el.p({ content: [el.r({ content: [el.t({ value: 'first' })] })] }), 'Before', 'body/0');
  assert.equal(body.paragraphs[0].text, 'first');
  // w14 attributes and mc in a fragment parse
  const [withId] = await parseWml(`<w:p w14:paraId="1A2B3C4D"><w:r><w:t xml:space="preserve"> spaced</w:t></w:r></w:p>`);
  assert.equal(withId.value.paraId, '1A2B3C4D');
  assert.equal(textOf(withId.value), ' spaced');
  const back = await WordprocessingMLPackage.load(await pkg.save());
  assert.deepEqual((await back.getBody()).paragraphs.map((p) => p.text), ['first', 'A', 'From XML', 'cell', 'from el']);
});

test('addresses, paraIds and outline on a loaded document', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('loadAndSave.docx'));
  const body = await pkg.getBody();
  const outline = await body.outline();                              // the text model's, async (CR-012 D3)
  assert.ok(outline.paragraphs.length > 5);
  assert.ok(outline.paragraphs.every((p) => /^body\/\d+/.test(p.address)));
  assert.ok(outline.paragraphs.some((p) => p.paraId), 'Word wrote paraIds');
  const third = outline.paragraphs[2];
  const p = body.paragraphAt(third.address);
  assert.equal(p.text, third.text);
  assert.equal(body.addressOf(p), third.address);
  assert.equal(body.paragraphAt({ paraId: third.paraId }).text, third.text);
  assert.equal(body.paragraphAt(`w14:${third.paraId.toLowerCase()}`).text, third.text);
  const byText = body.paragraphAt({ contains: third.text.slice(0, 8) });
  assert.ok(byText);
  // a new paragraph gets a paraId because the document uses them
  const added = p.insertParagraph('added', 'After');
  assert.match(added.paraId, /^[0-9A-F]{8}$/);
  assert.equal(body.addressOf(added), third.address.replace(/\d+$/, (n) => String(Number(n) + 1)));
  // tables get addresses and their paragraphs are nested under them
  if (outline.tables.length) {
    const t = outline.tables[0];
    assert.ok(outline.paragraphs.some((q) => q.address.startsWith(t.address + '/')));
  }
  // headers and footers through the package
  const doc = await pkg.outline();
  assert.equal(doc.headers.length, 3);
  assert.equal(doc.footers.length, 3);
  assert.ok(doc.headers.every((h) => /^rId\d+$/.test(h.relId)));
  const hp = doc.headers.find((h) => h.paragraphs.length > 0);
  if (hp) {
    const hpara = await pkg.paragraphAt(hp.paragraphs[0].address);
    assert.equal(hpara.text, hp.paragraphs[0].text);
  }
  // edits through views are saved
  p.insertText(' [edited]', 'End');
  const back = await WordprocessingMLPackage.load(await pkg.save());
  assert.ok((await back.getBody()).paragraphAt(third.address).text.endsWith(' [edited]'));
  assert.equal(new ZipPartStore(await pkg.save()).has('word/document.xml'), true);
});

test('body of a header; insertText Replace; clear; find', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('loadAndSave.docx'));
  const main = pkg.getMainDocumentPart();
  const header = main.headerParts[0];
  const hb = await header.getBody();
  const n = hb.paragraphs.length;
  hb.insertParagraph('Header line', 'End');
  assert.equal(hb.paragraphs.length, n + 1);
  assert.ok(hb.addressOf(hb.paragraphs.at(-1)).startsWith('header:rId'));
  const body = await pkg.getBody();
  const r = body.insertText('Only this', 'Replace');
  assert.equal(body.paragraphs.length, 1);
  assert.equal(r.text, 'Only this');
  assert.ok(main.contents.body.sectPr, 'section properties kept');
  body.clear();
  assert.equal(body.paragraphs.length, 0);
  assert.equal(find(main.contents, 'org_docx4j_wml.P').length, 0);
  const back = await OpcPackage.load(await pkg.save());
  const hb2 = await back.getMainDocumentPart().headerParts[0].getBody();
  assert.equal(hb2.paragraphs.at(-1).text, 'Header line');
});

test('run mapping: applyRunOptions / readRunOptions round trip, underline true, bad highlight', async () => {
  const { applyRunOptions, readRunOptions } = await import('../dist/index.mjs');
  const all = { bold: true, italic: true, underline: 'Double', strikeThrough: true, doubleStrikeThrough: true, subscript: true, superscript: false, name: 'Arial', size: 11.5, color: '#00FF00', highlightColor: '#FFFF00', style: 'Strong' };
  const rPr = applyRunOptions({}, all);
  assert.deepEqual(readRunOptions(rPr), all);
  assert.equal(rPr.sz.val, 23);
  assert.equal(rPr.highlight.val, 'yellow');
  assert.equal(readRunOptions(applyRunOptions({}, { underline: true })).underline, 'Single');
  assert.equal(readRunOptions(applyRunOptions(rPr, { underline: false })).underline, 'None');
  assert.equal(readRunOptions(applyRunOptions({}, { color: 'auto' })).color, 'auto');
  assert.equal(readRunOptions(applyRunOptions(rPr, { bold: false, name: '', color: '', highlightColor: null, style: '' })).bold, false);
  assert.deepEqual(Object.keys(rPr).filter((k) => ['b', 'bCs', 'rFonts', 'color', 'highlight', 'rStyle'].includes(k)), []);
  // since objects 0.6.0 (its CR-014) a highlight takes what Office JS's font.highlightColor takes: any #RRGGBB, snapped to
  // the highlight Word snaps it to, and a CSS name ('green' is CSS's #008000, so darkGreen); a name that is neither refused
  assert.equal(applyRunOptions({}, { highlightColor: '#123456' }).highlight.val, 'darkCyan');
  assert.equal(applyRunOptions({}, { highlightColor: 'green' }).highlight.val, 'darkGreen');
  assert.throws(() => applyRunOptions({}, { highlightColor: 'darkYellow' }), /Not a highlight colour/);
  assert.deepEqual(readRunOptions(undefined), { bold: false, italic: false, underline: 'None', strikeThrough: false, doubleStrikeThrough: false, subscript: false, superscript: false, name: '', size: 0, color: '', highlightColor: null, style: '' });
});

test('wml: the wrapper for content controls comes from the first decisive descendant', async () => {
  const tn = (els) => els.map((e) => e.value.TYPE_NAME);
  const sdtR = '<w:sdt><w:sdtPr><w:tag w:val="x"/></w:sdtPr><w:sdtContent><w:r><w:t>run</w:t></w:r></w:sdtContent></w:sdt>';
  assert.deepEqual(tn(await parseWml(sdtR)), ['org_docx4j_wml.SdtRun']);
  assert.equal((await parseWml(sdtR))[0].value.sdtContent.TYPE_NAME, 'org_docx4j_wml.CTSdtContentRun');
  assert.deepEqual(tn(await parseWml(sdtR, { wrapper: 'body' })), ['org_docx4j_wml.SdtBlock']);
  const sdtP = '<w:sdt><w:sdtContent><w:p><w:r><w:t>para</w:t></w:r></w:p></w:sdtContent></w:sdt>';
  assert.deepEqual(tn(await parseWml(sdtP)), ['org_docx4j_wml.SdtBlock']);
  // nested: the outer decision types the inner control from its container
  const nestedP = `<w:sdt><w:sdtContent>${sdtP}</w:sdtContent></w:sdt>`;
  const [outerP] = await parseWml(nestedP);
  assert.equal(outerP.value.TYPE_NAME, 'org_docx4j_wml.SdtBlock');
  assert.equal(outerP.value.sdtContent.content[0].value.TYPE_NAME, 'org_docx4j_wml.SdtBlock');
  const nestedR = `<w:sdt><w:sdtContent>${sdtR}</w:sdtContent></w:sdt>`;
  const [outerR] = await parseWml(nestedR);
  assert.equal(outerR.value.TYPE_NAME, 'org_docx4j_wml.SdtRun');
  assert.equal(outerR.value.sdtContent.content[0].value.TYPE_NAME, 'org_docx4j_wml.SdtRun');
  // a bookmark before the run is not decisive
  const withBookmark = '<w:sdt><w:sdtContent><w:bookmarkStart w:id="0" w:name="b"/><w:r><w:t>run</w:t></w:r><w:bookmarkEnd w:id="0"/></w:sdtContent></w:sdt>';
  assert.deepEqual(tn(await parseWml(withBookmark)), ['org_docx4j_wml.SdtRun']);
  // a row control
  const sdtTr = '<w:sdt><w:sdtContent><w:tr><w:tc><w:p/></w:tc></w:tr></w:sdtContent></w:sdt>';
  assert.deepEqual(tn(await parseWml(sdtTr)), ['org_docx4j_wml.CTSdtRow']);
  // nothing decisive: block
  assert.deepEqual(tn(await parseWml('<w:sdt><w:sdtContent/></w:sdt>')), ['org_docx4j_wml.SdtBlock']);
  assert.deepEqual(tn(await parseWml('<w:sdt><w:sdtPr><w:tag w:val="x"/></w:sdtPr></w:sdt>')), ['org_docx4j_wml.SdtBlock']);
  assert.deepEqual(tn(await parseWml('<w:sdt><w:sdtContent><w:sdt><w:sdtContent/></w:sdt></w:sdtContent></w:sdt>')), ['org_docx4j_wml.SdtBlock']);
  // customXml
  assert.deepEqual(tn(await parseWml('<w:customXml w:element="e"><w:r><w:t>x</w:t></w:r></w:customXml>')), ['org_docx4j_wml.CTCustomXmlRun']);
  assert.deepEqual(tn(await parseWml('<w:customXml w:element="e"><w:p/></w:customXml>')), ['org_docx4j_wml.CTCustomXmlBlock']);
  // the other rows still hold: siblings, run content, a global element
  assert.deepEqual(tn(await parseWml('<w:p/><w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>')), ['org_docx4j_wml.P', 'org_docx4j_wml.Tbl']);
  assert.deepEqual(tn(await parseWml('<w:t>x</w:t><w:tab/>')), ['org_docx4j_wml.Text', 'org_docx4j_wml.R.Tab']);
  const [settings] = await parseWml('<w:settings><w:zoom w:percent="100"/></w:settings>');
  assert.equal(settings.value.TYPE_NAME, 'org_docx4j_wml.CTSettings');
  await assert.rejects(() => parseWml('<w:settings/><w:settings/>'));
});

test('text inside a tracked insertion is read and searchable; deleted text is not', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const [p] = await body.insertXml('<w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r><w:ins w:id="1" w:author="a" w:date="2026-09-10T00:00:00Z"><w:r><w:t>inserted</w:t></w:r></w:ins><w:del w:id="2" w:author="a" w:date="2026-09-10T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>', 'End');
  assert.equal(p.text, 'kept inserted');
  assert.equal(p.runs.length, 2);
  const [hit] = body.search('inserted');
  assert.ok(hit);
  hit.font.bold = true;
  assert.equal(p.p.content[1].value.customXmlOrSmartTagOrSdt[0].value.rPr.b !== undefined, true);
  hit.insertText('added', 'Replace');
  assert.equal(p.text, 'kept added');
});

test('style is the display name, styleBuiltIn the Word.Style value, styleId the id', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const p = body.insertParagraph('x', 'End');
  // without the styles part unmarshalled: derived from the id
  p.styleBuiltIn = 'Toc1';
  assert.equal(p.styleId, 'TOC1', "Word's spelling of the id");
  assert.equal(p.style, 'TOC 1');
  assert.equal(p.styleBuiltIn, 'Toc1');
  p.style = 'Comment Text';
  assert.equal(p.styleId, 'CommentText');
  assert.equal(p.styleBuiltIn, 'Other');
  p.style = 'Heading 2';
  assert.equal(p.styleId, 'Heading2');
  p.style = 'Heading3';                           // an id is accepted too
  assert.equal(p.style, 'Heading 3');
  // with the styles part unmarshalled: names come from w:name, custom ones included
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  styles.style.push({ type: 'paragraph', styleId: 'MyStyle', name: { val: 'My Style' }, basedOn: { val: 'Normal' } });
  p.style = 'my style';
  assert.equal(p.styleId, 'MyStyle');
  assert.equal(p.style, 'My Style');
  assert.equal(p.styleBuiltIn, 'Other');
  p.style = 'heading 1';                          // the stored name of a built-in
  assert.equal(p.styleId, 'Heading1');
  assert.equal(p.style, 'Heading 1');
  assert.throws(() => { p.styleBuiltIn = 'Other'; }, RangeError);
  assert.equal(p.getRange().styleId, 'Heading1');
});

// CR-002 section 32 item 2, asked for by the editor: an edited w:t kept xml:space="preserve" once
// its text no longer needed it, so "Font styles " shortened to "Font X" differed in its bytes from a
// w:t made afresh, as the builders' t() and Word write one.
test('an edited w:t has xml:space="preserve" exactly when its text needs it', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const texts = (paragraph) => find(paragraph.p, 'org_docx4j_wml.Text').map((t) => [t.value, t.space ?? null]);

  const replaced = pkg.body.insertParagraph('Font styles ', 'End');
  assert.deepEqual(texts(replaced), [['Font styles ', 'preserve']]);
  pkg.body.replaceText('styles ', 'X');
  assert.deepEqual(texts(replaced), [['Font X', null]], 'a replace that no longer needs it drops it');

  const split = pkg.body.insertParagraph('Bold styles ', 'End');
  split.search('Bold')[0].font.bold = true;
  assert.deepEqual(texts(split), [['Bold', null], [' styles ', 'preserve']], 'so does the head of a split');

  const grown = pkg.body.insertParagraph('a b', 'End');
  grown.getRange('End').insertText(' ', 'End');
  assert.deepEqual(texts(grown), [['a b ', 'preserve']], 'and an edit that comes to need it gets it');
  assert.match(await pkg.getMainDocumentPart().getXml(), /<w:t>Font X<\/w:t>/);
});

// CR-002 section 20: Office JS Range.hyperlink. `address#location` separates the address from a
// location within it, so "#name" is a link inside the document (w:anchor) and an address is an
// external relationship of the range's part.
test('Range.hyperlink: an external link over a span, with its relationship', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const paragraph = pkg.body.insertParagraph('see the docs here', 'End');
  assert.equal(paragraph.getRange().hyperlink, '', 'no hyperlink to begin with');

  const span = paragraph.search('the docs')[0];
  span.hyperlink = 'https://docx4j.org/';
  assert.equal(span.hyperlink, 'https://docx4j.org/');
  assert.equal(paragraph.text, 'see the docs here', 'the text is untouched');

  const store = new ZipPartStore(await pkg.save());
  const xml = new TextDecoder().decode(store.loadSync('word/document.xml'));
  const id = /<w:hyperlink[^>]*r:id="([^"]+)"/.exec(xml)?.[1];
  assert.ok(id, 'a w:hyperlink with an r:id is written');
  // w:history is what Word and docx4j both write on a hyperlink they make. The value is `true`
  // where they write `1`: both are ST_OnOff, and this package marshals every boolean that way -
  // a re-marshalled Word document turns its own w:history="1" into "true" too.
  assert.match(xml, /<w:hyperlink[^>]*w:history="(1|true)"/);
  const rels = new TextDecoder().decode(store.loadSync('word/_rels/document.xml.rels'));
  assert.ok(rels.includes(`Id="${id}"`) && rels.includes('Target="https://docx4j.org/"')
    && rels.includes('TargetMode="External"'), 'and an external relationship for it');

  // the runs the link covers are exactly the span's
  const back = await WordprocessingMLPackage.load(await pkg.save());
  await back.getMainDocumentPart().getContents();
  const reloaded = back.body.paragraphs[0];
  assert.equal(reloaded.search('the docs')[0].hyperlink, 'https://docx4j.org/');
  assert.equal(reloaded.search('here')[0].hyperlink, '', 'outside the span there is none');
});

test('Range.hyperlink: a location inside the document, and removal', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const paragraph = pkg.body.insertParagraph('jump to chapter one', 'End');
  const range = paragraph.getRange();

  range.hyperlink = '#chapter1';
  assert.equal(range.hyperlink, '#chapter1', 'an anchor, with no relationship');
  const xml = new TextDecoder().decode(new ZipPartStore(await pkg.save()).loadSync('word/document.xml'));
  assert.ok(/<w:hyperlink[^>]*w:anchor="chapter1"/.test(xml));
  assert.ok(!/<w:hyperlink[^>]*r:id=/.test(xml), 'and no r:id');
  assert.match(xml, /<w:hyperlink[^>]*w:history="(1|true)"/, 'an internal link carries it too');

  // address and location together
  range.hyperlink = 'https://example.com/doc#section2';
  assert.equal(range.hyperlink, 'https://example.com/doc#section2');

  range.hyperlink = '';
  assert.equal(range.hyperlink, '');
  assert.equal(paragraph.text, 'jump to chapter one', 'the runs survive the unwrapping');
  const after = new TextDecoder().decode(new ZipPartStore(await pkg.save()).loadSync('word/document.xml'));
  assert.ok(!after.includes('<w:hyperlink'), 'and the holder is gone');
});

// CR-002 section 25: a link is styled as Word styles one. What Word does was measured through Office
// JS - test/README.md check 15, Word 16.0.20326.20158 on Windows, 2026-09-28 - and each case below is
// held to the paragraph XML Word wrote, less what is Word's own bookkeeping (w:rsid*, the w14 ids,
// the relationship id) and w:history's spelling (1 there, true here: both ST_OnOff).
const WORD_CHECK_15 = {
  A: '<w:p><w:r><w:t xml:space="preserve">Case A: an external link on </w:t></w:r><w:hyperlink r:id="" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>this text</w:t></w:r></w:hyperlink></w:p>',
  B: '<w:p><w:r><w:t xml:space="preserve">Case B: an internal link on </w:t></w:r><w:hyperlink w:anchor="_top" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>this text</w:t></w:r></w:hyperlink></w:p>',
  C: '<w:p><w:r><w:t xml:space="preserve">Case C: a link on </w:t></w:r><w:hyperlink r:id="" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>these strong words</w:t></w:r></w:hyperlink></w:p>',
  D: '<w:p><w:r><w:t xml:space="preserve">Case D: a link on </w:t></w:r><w:hyperlink r:id="" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:b/></w:rPr><w:t>this bold red text</w:t></w:r></w:hyperlink></w:p>',
  E: '<w:p><w:r><w:t xml:space="preserve">Case E: a link set and then </w:t></w:r><w:r><w:t>removed here</w:t></w:r></w:p>',
};

/** Word's bookkeeping and this package's namespace declarations out, so the markup can be compared. */
function comparable(xml) {
  return xml
    .replace(/ xmlns(:\w+)?="[^"]*"/g, '')
    .replace(/ (w14:\w+|w:rsid\w*)="[^"]*"/g, '')
    .replace(/ r:id="[^"]*"/g, ' r:id=""')
    .replace(/ w:history="(1|true)"/g, ' w:history="1"');
}

/** The paragraphs of a package's main part whose text starts `Case X:`, by X, as XML. */
async function casesOf(pkg) {
  const { parseXml, serializeXml } = await import('../dist/index.mjs');
  const doc = parseXml(await pkg.getMainDocumentPart().getXml());
  const out = {};
  const paragraphs = doc.getElementsByTagNameNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'p');
  for (let i = 0; i < paragraphs.length; i++) {
    const m = /^Case ([A-H]):/.exec(paragraphs[i].textContent);
    if (m) out[m[1]] = comparable(serializeXml(paragraphs[i]));
  }
  return out;
}

test('Range.hyperlink styles a link as Word does: the markup of test/README.md check 15', async () => {
  const { p: wp, r: wr } = await import('@docx4j/generated-objects-ts/builders/wml');
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const last = () => body.paragraphs.at(-1);
  body.insertParagraph('Case A: an external link on this text', 'End');
  last().search('this text')[0].hyperlink = 'https://example.com/a';
  body.insertParagraph('Case B: an internal link on this text', 'End');
  last().search('this text')[0].hyperlink = '#_top';
  // C: a run that already names a character style - Word replaces it, where section 25's request
  // said to keep it
  body.addObject(wp([wr('Case C: a link on '), wr('these strong words', { style: 'Strong' })]));
  last().search('these strong words')[0].hyperlink = 'https://example.com/c';
  // D: direct formatting - Word keeps the bold and drops the colour. The run starts as Word's did:
  // Office JS's font.bold wrote w:b alone, where the builders' bold writes w:b and w:bCs
  const boldRed = wr('this bold red text', { bold: true, color: '#FF0000' });
  delete boldRed.value.rPr.bCs;
  body.addObject(wp([wr('Case D: a link on '), boldRed]));
  last().search('this bold red text')[0].hyperlink = 'https://example.com/d';
  // E: set and removed - the style goes with the link
  body.insertParagraph('Case E: a link set and then removed here', 'End');
  last().search('removed here')[0].hyperlink = 'https://example.com/e';
  last().search('removed here')[0].hyperlink = '';

  const cases = await casesOf(pkg);
  for (const id of Object.keys(WORD_CHECK_15)) assert.equal(cases[id], WORD_CHECK_15[id], `case ${id}`);
});

test("Range.hyperlink: the Hyperlink definition is added on save where a document lacks it, and nothing else", async () => {
  // comments-two.docx defines no Hyperlink style, as a Word document has none until a link is made
  const lacking = await WordprocessingMLPackage.load(await fixture('comments-two.docx'));
  const styles = lacking.getMainDocumentPart().styleDefinitionsPart;
  assert.ok(!(await styles.getXml()).includes('w:styleId="Hyperlink"'));
  await lacking.getMainDocumentPart().getContents();
  lacking.body.paragraphs[0].getRange().hyperlink = 'https://example.com/';
  assert.equal(styles.isUnmarshalled, false, 'the setter reads nothing: the style is ensured on save');
  const back = await WordprocessingMLPackage.load(await lacking.save());
  const defined = (await back.getMainDocumentPart().styleDefinitionsPart.getContents()).style
    .find((s) => s.styleId === 'Hyperlink');
  assert.ok(defined, 'docx4j\'s default definition is spliced in');
  assert.equal(defined.type, 'character');
  assert.equal(defined.basedOn.val, 'DefaultParagraphFont');
  assert.equal(defined.rPr.color.themeColor, 'hyperlink', 'the theme colour, as Word writes it');
  assert.equal(defined.rPr.u.val, 'single');

  // a document that has it keeps its styles part byte for byte
  const having = await WordprocessingMLPackage.load(await fixture('hyperlink_dupe.docx'));
  await having.getMainDocumentPart().getContents();
  having.body.paragraphs[0].getRange().hyperlink = 'https://example.com/';
  const saved = new ZipPartStore(await having.save());
  const source = new ZipPartStore(await fixture('hyperlink_dupe.docx'));
  assert.deepEqual(saved.loadSync('word/styles.xml'), source.loadSync('word/styles.xml'));

  // and a clone still owes it
  const again = await WordprocessingMLPackage.load(await fixture('comments-two.docx'));
  await again.getMainDocumentPart().getContents();
  again.body.paragraphs[0].getRange().hyperlink = 'https://example.com/';
  const clone = await again.clone();
  assert.ok((await (await WordprocessingMLPackage.load(await clone.save())).getMainDocumentPart().styleDefinitionsPart.getXml())
    .includes('w:styleId="Hyperlink"'));
});

// CR-002 section 25's open question, a link over part of an existing link, as Word answered it
// through Office JS (test/README.md check 16, Word 16.0.20326.20158, 2026-09-28): a range that
// crosses a link's edge takes the whole of that link into the new one (F), a range inside a link
// replaces it with a link over the range alone (G), and removing a link from part of it removes
// all of it, style and all (H). All three are held to Word's XML: F's linked text is one run, as
// Word writes it, since the setter merges a new link's identical runs (the editor's request).
const WORD_CHECK_16_LINKS = {
  F: ['https://example.com/f2', 'https://example.com/f2', 'https://example.com/f2'],
  G: ['', 'https://example.com/g2', ''],
  H: ['', '', ''],
};
const WORD_CHECK_16_XML = {
  F: '<w:p><w:r><w:t xml:space="preserve">Case F: </w:t></w:r><w:hyperlink r:id="" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>alpha beta gamma</w:t></w:r></w:hyperlink></w:p>',
  G: '<w:p><w:r><w:t xml:space="preserve">Case G: </w:t></w:r><w:r><w:t xml:space="preserve">alpha </w:t></w:r><w:hyperlink r:id="" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>beta</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> gamma</w:t></w:r></w:p>',
  H: '<w:p><w:r><w:t xml:space="preserve">Case H: </w:t></w:r><w:r><w:t>alpha beta gamma</w:t></w:r></w:p>',
};

test('Range.hyperlink over part of an existing link does what Word does: check 16, cases F to H', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const steps = {
    F: [['alpha beta', 'https://example.com/f1'], ['beta gamma', 'https://example.com/f2']],
    G: [['alpha beta gamma', 'https://example.com/g1'], ['beta', 'https://example.com/g2']],
    H: [['alpha beta gamma', 'https://example.com/h1'], ['beta', '']],
  };
  const paragraphs = {};
  for (const [id, list] of Object.entries(steps)) {
    const p = (paragraphs[id] = pkg.body.insertParagraph(`Case ${id}: alpha beta gamma`, 'End'));
    for (const [target, address] of list) p.search(target, { matchCase: true })[0].hyperlink = address;
    assert.deepEqual(['alpha', 'beta', 'gamma'].map((w) => p.search(w)[0].hyperlink), WORD_CHECK_16_LINKS[id], `case ${id}: what each word reads`);
  }
  const cases = await casesOf(pkg);
  for (const id of ['F', 'G', 'H']) assert.equal(cases[id], WORD_CHECK_16_XML[id], `case ${id}`);

  // F: one link over the union, every run in it styled, and nothing outside it
  const holders = find(paragraphs.F.p, 'org_docx4j_wml.P.Hyperlink');
  assert.equal(holders.length, 1, 'one link');
  assert.equal(textOf(holders[0]), 'alpha beta gamma', 'over the whole of the old link and the range');
  assert.ok(find(holders[0], 'org_docx4j_wml.R').every((r) => r.rPr?.rStyle?.val === 'Hyperlink'));
  assert.equal(paragraphs.F.p.content[0].value.rPr, undefined, '"Case F: " is untouched');
});

// CR-002 section 25: a link set at a caret, as Office JS answered it (test/README.md check 19, Word
// 16.0.20326.20158, 2026-09-28): an empty range is refused with GeneralException and nothing changes -
// inside a link (I), in plain text (J), just after a link (K), and "" inside one (L). Reading at a
// caret gives the link it lies in, and a caret just after a link reads that link (K).
test('Range.hyperlink at a caret: refused as Office JS refuses it, and read as it reads it (check 19)', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const setUp = (id, link) => {
    const p = pkg.body.insertParagraph(`Case ${id}: alpha beta gamma`, 'End');
    if (link) p.search(link[0], { matchCase: true })[0].hyperlink = link[1];
    return p;
  };
  const inBeta = (p) => { const beta = p.search('beta')[0]; return new Range(p, beta.start + 1, beta.start + 1); };
  const afterAlpha = (p) => p.search('alpha')[0].getRange('End');
  const cases = [
    ['I', ['alpha beta gamma', 'https://example.com/i1'], inBeta, 'https://example.com/i2', 'https://example.com/i1'],
    ['J', null, inBeta, 'https://example.com/j1', ''],
    ['K', ['alpha', 'https://example.com/k1'], afterAlpha, 'https://example.com/k2', 'https://example.com/k1'],
    ['L', ['alpha beta gamma', 'https://example.com/l1'], inBeta, '', 'https://example.com/l1'],
  ];
  for (const [id, link, caretOf, address, reads] of cases) {
    const p = setUp(id, link);
    const caret = caretOf(p);
    assert.equal(caret.hyperlink, reads, `case ${id}: what the caret reads`);
    const before = JSON.stringify(plain(p.p));
    assert.throws(() => { caret.hyperlink = address; }, (e) => e.code === 'GeneralException', `case ${id}: refused`);
    assert.equal(JSON.stringify(plain(p.p)), before, `case ${id}: and nothing changed`);
  }
});

// CR-002 section 25, found while implementing it: the setter unwrapped every hyperlink of the
// paragraph, not the ones the range touched, so linking one word unlinked the others.
test('Range.hyperlink removes only the links the range touches', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const p = pkg.body.insertParagraph('one two three', 'End');
  const link = (word) => p.search(word)[0];
  link('one').hyperlink = 'https://example.com/one';
  link('three').hyperlink = 'https://example.com/three';
  link('two').hyperlink = 'https://example.com/two';
  assert.deepEqual(['one', 'two', 'three'].map((w) => link(w).hyperlink),
    ['https://example.com/one', 'https://example.com/two', 'https://example.com/three']);

  link('two').hyperlink = '';
  assert.deepEqual(['one', 'two', 'three'].map((w) => link(w).hyperlink), ['https://example.com/one', '', 'https://example.com/three']);
  assert.equal(p.text, 'one two three');
  // the style went with the link it belonged to, and only that one
  const styled = find(p.p, 'org_docx4j_wml.R').map((r) => r.rPr?.rStyle?.val ?? null);
  assert.equal(styled.filter((s) => s === 'Hyperlink').length, 2, `${styled}`);

  // an empty range reads the link it lies in, and nothing where there is none
  assert.equal(new Range(p, 9, 9).hyperlink, 'https://example.com/three');
  assert.equal(new Range(p, 5, 5).hyperlink, '');
});

test('Range.hyperlink under change tracking: the restyle is a formatting revision', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('a tracked link', 'End');
  pkg.author = { name: 'Ada' };
  await pkg.setChangeTrackingMode('TrackAll');
  pkg.body.paragraphs[0].search('link')[0].hyperlink = 'https://example.com/';
  const xml = await pkg.getMainDocumentPart().getXml();
  assert.match(xml, /<w:rStyle w:val="Hyperlink"\/><w:rPrChange [^>]*w:author="Ada"/);
  assert.ok(pkg.body.getTrackedChanges().some((c) => c.type === 'Formatted'));
});

test('Range.hyperlink: reads what Word wrote', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('hyperlink_dupe.docx'));
  await pkg.getMainDocumentPart().getContents();
  const links = pkg.body.paragraphs
    .map((p) => p.getRange().hyperlink)
    .filter((h) => h !== '');
  assert.ok(links.length > 0, 'the fixture has hyperlinks');
  for (const link of links) assert.match(link, /^https?:\/\/|^#/, link);
});

// CR-002 section 43: the docx4j-python session's report on Range.hyperlink (its CR-003 section 21.3
// items 5 to 8), and the same slice in insertContentControl. Every refusal comes before anything
// changes; a wrapper takes everything from the first run to the last; a tracked deletion between the
// runs is refused; a link over runs in an insertion goes between its halves.
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function packageWithBody(blocks) {
  const pkg = await WordprocessingMLPackage.createPackage();
  const main = pkg.getMainDocumentPart();
  await main.getContents();
  main.setXml(`<w:document xmlns:w="${W_NS}"><w:body>${blocks}</w:body></w:document>`);
  await main.getContents();
  return pkg;
}

const bodyOf = async (pkg) => (await pkg.getMainDocumentPart().getXml()).replace(/^.*<w:body>|<\/w:body>.*$/gs, '');
const relationshipsOf = async (pkg) => new TextDecoder().decode(new ZipPartStore(await pkg.save()).loadSync('word/_rels/document.xml.rels'));
const WRAPPERS = [
  ['Range.hyperlink', (range) => { range.hyperlink = 'https://example.com/'; }],
  ['insertContentControl', (range) => range.insertContentControl()],
];

test('Range.hyperlink: a refused link changes nothing - the links it touches, the relationships, the runs', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const p = pkg.body.insertParagraph('see this page now', 'End');
  p.search('this page')[0].insertContentControl();
  p.search('this')[0].hyperlink = 'https://example.com/inside';
  const before = await bodyOf(pkg);
  const relationships = await relationshipsOf(pkg);

  // "see this" crosses the control's edge: refused, as before, but now before anything changes
  assert.throws(() => { p.search('see this')[0].hyperlink = 'https://example.com/across'; }, /more than one run holder/);
  assert.equal(await bodyOf(pkg), before, 'the paragraph as it was: the inner link kept, no run split');
  assert.equal(await relationshipsOf(pkg), relationships, 'no orphan relationship');
  assert.equal(p.search('this')[0].hyperlink, 'https://example.com/inside');
});

test('Range.hyperlink and insertContentControl wrap what lies between the runs with them', async () => {
  for (const [name, wrap] of WRAPPERS) {
    const pkg = await packageWithBody('<w:p><w:r><w:t xml:space="preserve">alpha be</w:t></w:r><w:bookmarkStart w:id="0" w:name="mark"/>'
      + '<w:r><w:t xml:space="preserve">ta gamma</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>');
    const p = pkg.body.paragraphs[0];
    wrap(p.search('beta')[0]);
    // until section 43 the bookmark went and "ta" was left in two places: "alpha betata gamma"
    assert.equal(p.text, 'alpha beta gamma', name);
    assert.match(await bodyOf(pkg),
      /<w:t>be<\/w:t><\/w:r><w:bookmarkStart w:id="0" w:name="mark"\/><w:r>(<w:rPr>.*?<\/w:rPr>)?<w:t>ta<\/w:t><\/w:r><\/(w:hyperlink|w:sdtContent)>/, name);
  }
});

test('a range around a tracked deletion is refused by both wrappers, before anything changes', async () => {
  for (const [name, wrap] of WRAPPERS) {
    const pkg = await packageWithBody('<w:p><w:r><w:t xml:space="preserve">alpha be</w:t></w:r>'
      + '<w:del w:id="5" w:author="A" w:date="2026-10-12T00:00:00Z"><w:r><w:delText>XX</w:delText></w:r></w:del>'
      + '<w:r><w:t xml:space="preserve">ta gamma</w:t></w:r></w:p>');
    const before = await bodyOf(pkg);
    // the deletion has no text in the range's, so it was not seen: it went, and "ta" was doubled
    assert.throws(() => wrap(pkg.body.paragraphs[0].search('beta')[0]), /tracked deletion/, name);
    assert.equal(await bodyOf(pkg), before, name);
  }
});

test('Range.hyperlink over text in an insertion: between its halves, holding an insertion of its own', async () => {
  const pkg = await packageWithBody('<w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r>'
    + '<w:ins w:id="1" w:author="A" w:date="2026-10-12T00:00:00Z"><w:r><w:t>new text here</w:t></w:r></w:ins></w:p>');
  const p = pkg.body.paragraphs[0];
  p.search('text')[0].hyperlink = 'https://example.com/';
  const xml = await bodyOf(pkg);
  // a w:hyperlink cannot be in a w:ins: put there, it marshalled with an xsi:type
  assert.ok(!xml.includes('xsi:type'), xml);
  const form = /<w:ins w:id="1"[^>]*><w:r><w:t xml:space="preserve">new <\/w:t><\/w:r><\/w:ins><w:hyperlink [^>]*><w:ins w:id="(\d+)" w:author="A"[^>]*><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t>text<\/w:t><\/w:r><\/w:ins><\/w:hyperlink><w:ins w:id="(\d+)" w:author="A"[^>]*><w:r><w:t xml:space="preserve"> here<\/w:t><\/w:r><\/w:ins>/.exec(xml);
  assert.ok(form, xml);
  assert.equal(new Set(['1', form[1], form[2]]).size, 3, 'each insertion its own w:id');

  const back = await WordprocessingMLPackage.load(await pkg.save());
  await back.getMainDocumentPart().getContents();
  assert.equal(back.body.paragraphs[0].text, 'kept new text here');
  assert.equal(back.body.paragraphs[0].search('text')[0].hyperlink, 'https://example.com/');

  // the same for text typed under tracking and then linked, the case the engine itself makes
  const typed = await WordprocessingMLPackage.createPackage();
  typed.body.insertParagraph('kept', 'End');
  typed.author = { name: 'Ada' };
  await typed.setChangeTrackingMode('TrackAll');
  const para = typed.body.paragraphs[0];
  para.insertText(' and a link', 'End');
  para.search('link')[0].hyperlink = 'https://example.com/';
  const tracked = await bodyOf(typed);
  assert.ok(!tracked.includes('xsi:type'), tracked);
  assert.match(tracked, /<w:hyperlink [^>]*><w:ins [^>]*w:author="Ada"[^>]*><w:r>.*?<w:t>link<\/w:t><\/w:r><\/w:ins><\/w:hyperlink>/);
  assert.equal(para.search('link')[0].hyperlink, 'https://example.com/');
});

// CR-002 section 22.2: pkg.styles.ensure(ids) splices in a style the document lacks, with what it
// is based on and linked to. The need is sharper than it looks: docx4j's own styles.xml - which
// createPackage writes verbatim - carries nine definitions COMMENTED OUT, the six note styles among
// them, so a created document has no FootnoteText although the file appears to contain one.
test('styles.ensure splices a missing style in with its basedOn and link closure', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const styles = pkg.getMainDocumentPart().styleDefinitionsPart;

  // the defaults do NOT define it, the appearance of the XML notwithstanding
  const xml = await styles.getXml();
  assert.ok(xml.includes('w:styleId="FootnoteText"'), 'the text mentions it');
  assert.ok(!xml.replace(/<!--[\s\S]*?-->/g, '').includes('w:styleId="FootnoteText"'), 'but only inside a comment');

  const added = await pkg.styles.ensure('FootnoteText');
  assert.deepEqual(added, ['FootnoteTextChar', 'FootnoteText'],
    'the closure, in dependency order: the linked character style, then itself (Normal and '
    + 'DefaultParagraphFont are already defined, so they are left alone)');
  const defined = styles.contents.style.map((s) => s.styleId);
  for (const id of added) assert.ok(defined.includes(id), id);
  const footnote = styles.contents.style.find((s) => s.styleId === 'FootnoteText');
  assert.equal(footnote.type, 'paragraph');
  assert.equal(footnote.name.val, 'footnote text');
  assert.equal(footnote.link.val, 'FootnoteTextChar');

  // idempotent, and a document's own definition always wins over the default
  assert.deepEqual(await pkg.styles.ensure(['FootnoteText', 'Normal']), []);
  footnote.name.val = 'my footnote text';
  await pkg.styles.ensure('FootnoteText');
  assert.equal(styles.contents.style.filter((s) => s.styleId === 'FootnoteText').length, 1, 'not duplicated');
  assert.equal(styles.contents.style.find((s) => s.styleId === 'FootnoteText').name.val, 'my footnote text', 'not overwritten');

  // an id nothing can define says so rather than inventing one
  await assert.rejects(() => pkg.styles.ensure('NoSuchStyle'), /No definition to splice/);

  // and it survives a round trip
  const back = await WordprocessingMLPackage.load(await pkg.save());
  const backStyles = await back.getMainDocumentPart().styleDefinitionsPart.getContents();
  assert.ok(backStyles.style.some((s) => s.styleId === 'FootnoteTextChar'));
});

test('styles.ensure leaves a document that has the styles byte for byte', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('loadAndSave.docx'));
  const styles = pkg.getMainDocumentPart().styleDefinitionsPart;
  assert.deepEqual(await pkg.styles.ensure(['Normal', 'Heading1']), [], 'nothing added');
  assert.equal(styles.isUnmarshalled, false, 'and the part was never unmarshalled');
  const saved = new ZipPartStore(await pkg.save());
  const source = new ZipPartStore(await fixture('loadAndSave.docx'));
  assert.deepEqual(saved.loadSync('word/styles.xml'), source.loadSync('word/styles.xml'));
});

// CR-002 section 31, from the review of the release: ensure wrote what it could and then threw at
// an unknown id, and a styles part whose XML the text check missed was unmarshalled - and so
// re-marshalled on save - even when nothing was added.
test('styles.ensure changes nothing when it throws, and keeps a part the text check misses', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const styles = pkg.getMainDocumentPart().styleDefinitionsPart;
  await assert.rejects(() => pkg.styles.ensure(['FootnoteText', 'Bogus']), /No definition to splice for the style Bogus/);
  assert.equal(styles.isUnmarshalled, false, 'the part was not even unmarshalled');
  assert.ok(!(await styles.getXml()).replace(/<!--[\s\S]*?-->/g, '').includes('w:styleId="FootnoteTextChar"'),
    'and FootnoteTextChar, first in the closure, was not written');
  await assert.rejects(() => pkg.styles.ensure(['FootnoteText', '']), /Not a styleId/);
  assert.equal(styles.isUnmarshalled, false);

  // single quotes: the text check misses them, and a private read answers instead
  const quoted = await WordprocessingMLPackage.createPackage();
  const part = quoted.getMainDocumentPart().styleDefinitionsPart;
  const xml = (await part.getXml()).replace(/w:styleId="([^"]*)"/g, "w:styleId='$1'");
  part.setXml(xml);
  assert.deepEqual(await quoted.styles.ensure('Normal'), []);
  assert.equal(part.isUnmarshalled, false, 'nothing to add, so nothing unmarshalled');
  assert.equal(await part.getXml(), xml, 'and the part is as it was');
});

// CR-002 section 26: regular expressions in SearchOptions, and group references in a replacement.
// The three traps its review note named are each asserted here, since each would be a silent defect.
test('matchRegExp: searching and replacing with a regular expression', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('Order 1234 shipped; order 99 pending', 'End');
  const body = pkg.body;

  assert.equal(body.search('\\d+', { matchRegExp: true }).length, 2);
  assert.deepEqual(body.search('\\d+', { matchRegExp: true }).map((r) => r.text), ['1234', '99']);
  assert.equal(body.search('ORDER', { matchRegExp: true }).length, 2, 'case-insensitive by default');
  assert.equal(body.search('ORDER', { matchRegExp: true, matchCase: true }).length, 0);

  // group references: $1, $& and $$
  const p = pkg.body.paragraphs[0];
  assert.equal(p.replaceText('(\\d+)', '[$1]', { matchRegExp: true }), 2);
  assert.equal(p.text, 'Order [1234] shipped; order [99] pending');
  pkg.body.insertParagraph('a-b', 'End');
  const second = pkg.body.paragraphs[1];
  second.replaceText('(a)-(b)', '$2-$1 ($&) $$', { matchRegExp: true });
  assert.equal(second.text, 'b-a (a-b) $');

  // a reference to a group the pattern does not have expands to nothing, as JavaScript does
  pkg.body.insertParagraph('xyz', 'End');
  pkg.body.paragraphs[2].replaceText('(x)', '$1$5', { matchRegExp: true });
  assert.equal(pkg.body.paragraphs[2].text, 'xyz');
});

test('matchRegExp: the three traps of section 26\'s review note', async () => {
  const { searchPattern } = await import('../dist/index.mjs');
  // 1. findAll keeps its shape; matchesOf is what carries the groups
  const { findAll, matchesOf } = await import('../dist/index.mjs');
  assert.deepEqual(findAll('ab', searchPattern('(a)', { matchRegExp: true })), [[0, 1]]);
  assert.equal(matchesOf('ab', searchPattern('(a)', { matchRegExp: true }))[0][1], 'a', 'the group is there');

  // 2. the u flag is on the regexp branch only - it would reject the wildcard branch's escapes
  assert.ok(searchPattern('a', { matchRegExp: true }).flags.includes('u'));
  assert.ok(!searchPattern('a', { matchWildcards: true }).flags.includes('u'));
  assert.ok(!searchPattern('a-b').flags.includes('u'));
  assert.doesNotThrow(() => searchPattern('[a-z]', { matchWildcards: true }), 'the wildcard class still compiles');
  assert.doesNotThrow(() => searchPattern('a-b'), 'and so does an escaped hyphen');

  // 3. matchWholeWord wraps a user expression in a group, or an alternation escapes the guards
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('dogma and a cat', 'End');
  assert.equal(pkg.body.search('cat|dog', { matchRegExp: true, matchWholeWord: true }).length, 1,
    'cat matches, dog inside dogma does not');
  assert.equal(pkg.body.search('cat|dog', { matchRegExp: true, matchWholeWord: true })[0].text, 'cat');
  // and the group numbers a replacement refers to are unshifted by that wrapper
  pkg.body.insertParagraph('cat', 'End');
  pkg.body.paragraphs[1].replaceText('(c)(a)t', '$2$1', { matchRegExp: true, matchWholeWord: true });
  assert.equal(pkg.body.paragraphs[1].text, 'ac');

  // matchRegExp with matchWildcards is an error, not a silent precedence
  assert.throws(() => searchPattern('x', { matchRegExp: true, matchWildcards: true }), /choose one/);
});

// CR-002 section 32 item 1, found by the editor's agreement suite: a hit could start or end inside a
// grapheme cluster - half of an emoji's surrogate pair under a wildcard class (the wildcard branch
// counts UTF-16 units), or an Arabic letter without its combining mark under \p{L}+. Replacing one
// split a character, and half a surrogate pair is saved as U+FFFD. Such hits are dropped now.
test('a search never returns a hit that splits a character', async () => {
  const { searchPattern, findAll } = await import('../dist/index.mjs');
  const pkg = await WordprocessingMLPackage.createPackage();
  const emoji = pkg.body.insertParagraph('a\u{1F600}b', 'End');
  assert.equal(emoji.text.length, 4, 'the emoji is two UTF-16 units');
  assert.deepEqual(emoji.search('[!a-z ]', { matchWildcards: true }).map((r) => r.text), ['\r'],
    "each half of the pair matched the class; neither is a hit; the paragraph's mark is, as Word's (check 58 case 13, K7)");
  assert.equal(pkg.body.replaceText('[!a-z ]', 'X', { matchWildcards: true }), 0);
  assert.equal(emoji.text, 'a\u{1F600}b', 'and a replace leaves the emoji whole');
  // ? is a code point, the pair whole, as Word's (check 58 case 13; CR-002 section 32, K4)
  assert.deepEqual(emoji.search('?', { matchWildcards: true }).map((r) => r.text), ['a', '\u{1F600}', 'b', '\r'], "and the paragraph's mark, as Word's (K7)");
  assert.deepEqual(emoji.search('a?b', { matchWildcards: true }).map((r) => r.text), ['a\u{1F600}b']);

  // a letter and the fatha on it (U+064E) are one cluster: \p{L}+ stops before the mark
  const arabic = pkg.body.insertParagraph('\u0628\u064E \u062A', 'End');
  assert.deepEqual(arabic.search('\\p{L}+', { matchRegExp: true }).map((r) => r.text), ['\u062A'],
    'the letter without its mark is not a hit; the bare letter after the space is');
  assert.deepEqual(arabic.search('\\p{L}\\p{M}', { matchRegExp: true }).map((r) => r.text), ['\u0628\u064E'],
    'a match of the whole cluster is');

  // findAll, the exported span form, drops the same hits; Latin text is untouched by all this
  assert.deepEqual(findAll('a\u{1F600}b', searchPattern('[!a-z ]', { matchWildcards: true })), []);
  assert.deepEqual(findAll('cat hat', searchPattern('?at', { matchWildcards: true })), [[0, 3], [4, 7]]);
});

// CR-002 section 64, the editor's finding (2026-10-26): the clusters were found by segmenting the whole text, which V8's
// segmenter does in time quadratic in its length, so a wildcard search across a long body never came back. Each stretch
// between control characters is segmented on its own now, as the whole text's segmentation has it.
test("a search's character boundaries are the whole text's, found a stretch between controls at a time, and a long body's search is quick", async () => {
  const { matchesOf, wildcardMatchesAcross } = await import('../dist/index.mjs');
  const segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
  const texts = [
    'e\u0301\re\u0301x', 'a\u0301\r\nb', '\u{1F1E6}\u{1F1FA}\u{1F1E6}\r\u{1F1FA}\u{1F1E6}', '\u{1F469}\u200D\u{1F4BB}x\t\u{1F44D}\u{1F3FD}',
    'ab\u0300\u000Bc\u0301d', '\u0915\u094D\u0937\u093F\u0002x\u0301', 'x\u0085\u0301y', '\u{1F600}\u0000\u{1F600}\u2019',
  ];
  for (const text of texts) {
    const starts = new Set([...segmenter.segment(text)].map((segment) => segment.index)).add(text.length);
    for (const length of [1, 2, 3]) {
      const expected = [];
      for (let i = 0; i + length <= text.length; i++) if (starts.has(i) && starts.has(i + length)) expected.push(i);
      // the span of the length at each offset, matched alone: matchesOf keeps it where both its ends are boundaries
      const kept = [];
      for (let i = 0; i + length <= text.length; i++) {
        if (matchesOf(text, new RegExp(`(?<=^[\\s\\S]{${i}})[\\s\\S]{${length}}`, 'g')).length > 0) kept.push(i);
      }
      assert.deepEqual(kept, expected, `${JSON.stringify(text)}, length ${length}`);
    }
  }
  // the editor's shape: 9,178 paragraphs, each with a curly apostrophe, joined by their marks (510,000 characters)
  const paragraph = 'The quick brown fox\u2019s jumps over the lazy dog, twice.';
  const body = Array(9178).fill(paragraph).join('\r');
  const started = performance.now();
  assert.equal(matchesOf(body, /f.x/g).length, 9178);
  const segment = { text: paragraph, start: 0, item: { name: { localPart: 't' } } };
  const pieces = Array(9178).fill(0).map(() => ({ segments: [segment], from: 0, to: paragraph.length, length: paragraph.length, mark: true }));
  assert.equal(wildcardMatchesAcross(pieces, '.^13T', {}).length, 9177);
  assert.ok(performance.now() - started < 10_000, `${Math.round(performance.now() - started)} ms; the whole text segmented at once took minutes`);
});

test('Word wildcards keep their own \\1 replacement syntax', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('the quick fox', 'End');
  // a wildcard group is (...) as in Word, and the replacement names it \1
  assert.equal(pkg.body.paragraphs[0].replaceText('(quick) (fox)', '\\2 \\1', { matchWildcards: true }), 1);
  assert.equal(pkg.body.paragraphs[0].text, 'the fox quick');

  // Section 26 changed what a wildcard pattern with parentheses finds: f(x) matched the text "f(x)"
  // and now groups, as Word's wildcards do, so it matches "fx"; \( is the literal. An unbalanced one
  // is refused naming the caller's pattern, not the translation's SyntaxError (section 31).
  const { searchPattern, findAll } = await import('../dist/index.mjs');
  assert.deepEqual(findAll('fx f(x)', searchPattern('f(x)', { matchWildcards: true })), [[0, 2]]);
  assert.deepEqual(findAll('fx f(x)', searchPattern('f\\(x\\)', { matchWildcards: true })), [[3, 7]]);
  assert.throws(() => searchPattern('f(x', { matchWildcards: true }),
    (e) => e.name === 'Docx4JException' && /Not a valid wildcard pattern: f\(x$/.test(e.message) && e.cause instanceof SyntaxError);
});

// CR-002 section 31: section 26 gave the paragraph's and the body's replaceText group references,
// and missed the range's.
test('Range.replaceText expands group references as the paragraph does', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const p = pkg.body.insertParagraph('cat and cat', 'End');
  assert.equal(p.getRange().replaceText('(c)(a)t', '$2$1', { matchRegExp: true }), 2);
  assert.equal(p.text, 'ac and ac');
  const q = pkg.body.insertParagraph('the quick fox', 'End');
  q.getRange().replaceText('(quick) (fox)', '\\2 \\1', { matchWildcards: true });
  assert.equal(q.text, 'the fox quick');
  // within the span only, and at the right offsets when the span does not start the paragraph
  const r = pkg.body.insertParagraph('ab ab ab', 'End');
  const [, middle] = r.search('ab');
  assert.equal(middle.replaceText('(a)(b)', '$2$1', { matchRegExp: true }), 1);
  assert.equal(r.text, 'ab ba ab');
});

// CR-006: XPath over the WordprocessingML tree, through a binder recorded while marshalling.
// docx4j does it with a JAXB Binder; here jsonix 3.4.0's onElement callback records which object
// each marshalled element came from (objects CR-007 passes it through marshalNode).
test('selectObjects: the objects an XPath selects, with their paths', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('First', 'End').styleBuiltIn = 'Heading1';
  pkg.body.insertParagraph('Second', 'End');
  pkg.body.insertParagraph('Third', 'End').styleBuiltIn = 'Heading1';

  const all = await pkg.selectObjects('//w:p');
  assert.equal(all.length, 3);
  assert.deepEqual(all.map((b) => b.path), [
    '/w:document/w:body[1]/w:p[1]', '/w:document/w:body[1]/w:p[2]', '/w:document/w:body[1]/w:p[3]',
  ]);
  // the object is the one in the tree, by identity - the whole point of the binder
  const content = pkg.getMainDocumentPart().contents.body.content;
  assert.equal(all[0].object, content[0].value);
  assert.equal(all[2].object, content[2].value);

  const headings = await pkg.selectObjects("//w:p[w:pPr/w:pStyle/@w:val='Heading1']");
  assert.deepEqual(headings.map((b) => b.path), ['/w:document/w:body[1]/w:p[1]', '/w:document/w:body[1]/w:p[3]']);

  // an attribute maps to the object of the element that owns it, and says which attribute
  const attrs = await pkg.selectObjects('//w:pStyle/@w:val');
  assert.equal(attrs.length, 2);
  assert.equal(attrs[0].attribute, 'w:val');
  assert.equal(attrs[0].path, '/w:document/w:body[1]/w:p[1]/w:pPr[1]/w:pStyle[1]/@w:val');
  assert.equal(attrs[0].object, content[0].value.pPr.pStyle, 'the w:pStyle object, not the w:p');

  // the DOM is a snapshot: changing it changes nothing, and the part keeps its own contents
  attrs[0].node.value = 'Heading9';
  assert.equal(content[0].value.pPr.pStyle.val, 'Heading1', 'the tree is untouched');
  assert.match(await pkg.getMainDocumentPart().getXml(), /w:val="Heading1"/);
});

test('Body.select: the content-API view of each hit, and the Bound where there is none', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('Heading', 'End').styleBuiltIn = 'Heading1';
  pkg.body.insertParagraph('Body text', 'End');
  pkg.body.insertTable(2, 2, 'End', [['a', 'b'], ['c', 'd']]);

  const kind = async (xpath) => (await pkg.body.select(xpath)).map((h) => h.constructor.name);
  assert.deepEqual(await kind("//w:p[w:pPr/w:pStyle/@w:val='Heading1']"), ['Paragraph']);
  assert.deepEqual(await kind('//w:tbl'), ['Table']);
  assert.deepEqual(await kind('//w:tr'), ['TableRow', 'TableRow']);
  assert.deepEqual(await kind('//w:tc'), ['TableCell', 'TableCell', 'TableCell', 'TableCell']);
  // a run or a text node has no view of its own in Office JS, so it maps to a Range over its paragraph
  assert.deepEqual([...new Set(await kind('//w:t'))], ['Range']);
  // and anything else comes back as the Bound
  const [pPr] = await pkg.body.select('//w:pPr');
  assert.equal(pPr.path, '/w:document/w:body[1]/w:p[1]/w:pPr[1]');
  assert.ok(pPr.node, 'a Bound carries its node');

  // a selected view is usable: this is what makes a structural replace one line for a caller
  const [heading] = await pkg.body.select("//w:p[w:pPr/w:pStyle/@w:val='Heading1']");
  assert.equal(heading.text, 'Heading');
  assert.equal(heading.styleBuiltIn, 'Heading1');
  heading.getRange('End').insertText(' edited', 'End');
  assert.equal(pkg.body.paragraphs[0].text, 'Heading edited');
});

// CR-002 section 31, from the review of the release: the view map kept the first view registered for
// an object and registered a paragraph's run items first, so an inline control came back as a Range;
// it registered top-level tables and one level of run children only; and an attribute or a text node
// came back as its element's view, losing what matched.
test('Body.select: the most specific view at any depth, and the Bound for an attribute or text', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const p = pkg.body.insertParagraph('one two three', 'End');
  p.search('two')[0].insertContentControl();
  p.search('three')[0].hyperlink = 'https://example.com/';
  const table = pkg.body.insertTable(1, 1, 'End', [['outer']]);
  table.getCell(0, 0).body.insertTable(1, 1, 'End', [['inner']]);
  pkg.author = { name: 'Ada' };
  await pkg.setChangeTrackingMode('TrackAll');
  pkg.body.insertParagraph('plain', 'End').getRange('End').insertText(' inserted', 'End');

  const kind = async (xpath) => (await pkg.body.select(xpath)).map((h) => h.constructor.name);
  assert.deepEqual(await kind('//w:sdt'), ['ContentControl'], 'an inline control is its own view');
  assert.deepEqual(await kind('//w:tbl'), ['Table', 'Table'], 'a nested table is a Table');
  assert.deepEqual(await kind('//w:tbl//w:tbl//w:tc'), ['TableCell']);
  // a run's content maps to the paragraph's Range wherever the run sits
  assert.deepEqual(await kind('//w:sdt//w:t'), ['Range'], 'in an inline control');
  assert.deepEqual(await kind('//w:hyperlink//w:t'), ['Range'], 'in a hyperlink');
  assert.deepEqual([...new Set(await kind('//w:ins//w:t'))], ['Range'], 'in an insertion');
  // and the hyperlink itself has no view
  const [link] = await pkg.body.select('//w:hyperlink');
  assert.ok(link.path.endsWith('/w:hyperlink[1]'), 'a w:hyperlink is the Bound');

  // an attribute or a text node is the Bound, never its element's view, so what matched survives
  const [rid] = await pkg.body.select('//w:hyperlink/@r:id');
  assert.equal(rid.attribute, 'r:id');
  const [text] = await pkg.body.select("//w:t[.='one ']/text()");
  assert.ok(text.path.endsWith('/w:t[1]/text()'), text.path);
  assert.equal(text.node.nodeValue, 'one ');
});

test('pkg.selectObjects marshals the part once, for the snapshot', async () => {
  // it used to marshal a second node only to ready the engine; the engine is readied on the snapshot
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('text', 'End');
  const main = pkg.getMainDocumentPart();
  let extra = 0;
  const marshal = main.marshalToNode.bind(main);
  main.marshalToNode = () => { extra++; return marshal(); };
  assert.equal((await pkg.selectObjects('//w:p')).length, 1);
  assert.equal((await pkg.body.select('//w:p')).length, 1);
  assert.equal(extra, 0);
});

// CR-006 section 10, found by the editor: pathOf counted a node's preceding siblings afresh for
// every node and every ancestor, quadratic in a parent's children - 21 s in Chromium for the 6,972
// hits of a 7,088-paragraph body. In Node over xmldom 30,000 siblings took 4.2 s that way and take
// 14 ms now, so the limit below is far from both.
test("boundsOf counts a parent's children once, not once per hit", async () => {
  const { parseXml, boundsOf, pathOf } = await import('../dist/index.mjs');
  const n = 30000;
  const doc = parseXml(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${'<w:p/>'.repeat(n)}</w:body></w:document>`);
  const nodes = Array.from(doc.documentElement.firstChild.childNodes);
  const started = performance.now();
  const bounds = boundsOf(nodes, { root: doc.documentElement, objects: new WeakMap() });
  const elapsed = performance.now() - started;
  assert.ok(elapsed < 1000, `${Math.round(elapsed)} ms for ${n} siblings`);
  assert.equal(bounds[n - 1].path, `/w:document/w:body[1]/w:p[${n}]`);
  assert.equal(pathOf(nodes[41]), '/w:document/w:body[1]/w:p[42]', 'pathOf on its own agrees');

  // positions still count siblings of the same name only, and attributes and text hang off them
  const mixed = parseXml('<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/><w:tbl/><w:p w:rsidR="1">x</w:p></w:body>');
  const [p1, tbl, p2] = Array.from(mixed.documentElement.childNodes);
  const hits = boundsOf([p1, tbl, p2, p2.getAttributeNode('w:rsidR'), p2.firstChild], { root: mixed.documentElement, objects: new WeakMap() });
  assert.deepEqual(hits.map((b) => b.path),
    ['/w:body/w:p[1]', '/w:body/w:tbl[1]', '/w:body/w:p[2]', '/w:body/w:p[2]/@w:rsidR', '/w:body/w:p[2]/text()']);
});

test('selectObjects reaches a wildcard child through the imported copy', async () => {
  // jsonix writes any-content with importNode, so the element in the snapshot is a COPY of the tree
  // node; the binder maps the copy back to the ORIGINAL (jsonix-CR-006 section 2, finding 3). Without
  // that line a select could not reach exactly the content the model does not bind - here the slicer
  // inside an a:graphicData, which nothing in the model types (CR-004 section 7). Since CR-010 phase 4
  // the frame's mc:AlternateContent is kept, and the whole frame is DOM in its Choice.
  const { DefaultXPathEngine } = await import('../dist/index.mjs');
  const pkg = await OpcPackage.load(await fixture('cr022-slicers-timelines.xlsx'));
  const drawing = pkg.parts.get('/xl/drawings/drawing1.xml');
  await drawing.getContents();
  const engine = new DefaultXPathEngine();
  await engine.ready(await drawing.marshalToNode());

  const hits = await drawing.selectObjects("//*[local-name()='slicer']", { engine });
  assert.equal(hits.length, 1);
  assert.equal(hits[0].path, '/xdr:wsDr/xdr:twoCellAnchor[1]/mc:AlternateContent[1]/mc:Choice[1]/xdr:graphicFrame[1]/a:graphic[1]/a:graphicData[1]/sle:slicer[1]');
  assert.equal(hits[0].object?.nodeName, 'sle:slicer', 'the object of DOM content is the node itself');
  assert.notEqual(hits[0].object, hits[0].node, 'and it is the node in the TREE, not the snapshot copy');
  // which is what makes it usable: editing it edits the document
  hits[0].object.setAttribute('name', 'Renamed');
  assert.match(await drawing.getXml(), /name="Renamed"/);
});

test('CR-002 section 68: text put between two items of one run lands there, every location, tracked or not', async () => {
  const SYM = '<w:sym w:font="Wingdings" w:char="F04A"/>';
  const make = async (items, track = false) => {
    const pkg = await WordprocessingMLPackage.createPackage();
    const [p] = await parseWml(`<w:p><w:r><w:t>[</w:t></w:r><w:r>${items}</w:r><w:r><w:t>]</w:t></w:r></w:p>`);
    pkg.body.insertElement(p, 'End');
    if (track) pkg.changeTrackingMode = 'TrackAll';
    return pkg.body.paragraphs.at(-1);
  };
  const TABS = '<w:tab/><w:tab/><w:tab/>';
  const span = (r) => `[${r.start},${r.end}) ${JSON.stringify(r.text)}`;
  for (const track of [false, true]) {
    const mode = track ? 'tracked' : 'untracked';
    const cases = [
      [2, 2, 'Before', '[\tx\t\t]'], [2, 2, 'After', '[\tx\t\t]'], [2, 2, 'Start', '[\tx\t\t]'], [2, 2, 'End', '[\tx\t\t]'],
      [1, 2, 'After', '[\tx\t\t]'], [2, 3, 'Start', '[\tx\t\t]'], [2, 3, 'Before', '[\tx\t\t]'], [1, 3, 'End', '[\t\tx\t]'],
    ];
    for (const [a, b, location, want] of cases) {
      const p = await make(TABS, track);
      assert.equal(p.text, '[\t\t\t]');
      const r = new Range(p, a, b).insertText('x', location);
      // tracked, the paragraph's text holds the insertion as Office JS reads it, as untracked
      assert.equal(p.text, want, `${mode} [${a},${b}) ${location}: 1c298b4 put it at the run's start or end`);
      assert.equal(r.text, 'x', `${mode} [${a},${b}) ${location}: the returned range reads what went in`);
    }
    let p = await make(TABS, track);
    const r = new Range(p, 2, 3).insertText('x', 'Replace');
    assert.equal(span(r), '[2,3) "x"', mode);
    assert.equal(p.text, '[\tx\t]', `${mode}: Replace takes the middle tab`);
    for (const [items, text, want] of [[`${SYM}${SYM}`, '[((]', '[(x(]'], [`${SYM}<w:tab/>`, '[(\t]', '[(x\t]']]) {
      p = await make(items, track);
      assert.equal(p.text, text);
      assert.equal(new Range(p, 2, 2).insertText('x', 'Before').text, 'x', mode);
      assert.equal(p.text, want, mode);
    }
  }
  // the writers of run-level items, by the same split
  let p = await make(TABS);
  await new Range(p, 2, 2).insertOoxml(`<w:p xmlns:w="${W}"><w:r><w:t>x</w:t></w:r></w:p>`, 'Before');
  assert.equal(p.text, '[\tx\t\t]', 'insertOoxml inline');
  p = await make(TABS);
  new Range(p, 2, 2).insertContentControl().insertText('x', 'Start');
  assert.equal(p.text, '[\tx\t\t]', 'insertContentControl');
  p = await make(TABS);
  p.insertItemsAt(2, await parseWml('<w:r><w:t>x</w:t></w:r>'));
  assert.equal(p.text, '[\tx\t\t]', 'insertItemsAt');
  p = await make(TABS);
  await new Range(p, 2, 2).insertComment('c');
  assert.deepEqual(p.p.content.map((c) => c.name.localPart === 'r' ? c.value.content.map((i) => i.name.localPart).join('+') : c.name.localPart),
    ['t', 'tab', 'commentRangeStart', 'commentRangeEnd', 'commentReference', 'tab+tab', 't'], "insertComment's markers: 1c298b4 put them before the run");
  // a w:t beside the item in one run, the run-level writers at the point between them (docx4j-python's second shape)
  const shapeOf = (q) => q.p.content.map((c) => c.name.localPart === 'r' ? c.value.content.map((i) => i.name.localPart).join('+') : c.name.localPart);
  for (const track of [false, true]) {
    const mode = track ? 'tracked' : 'untracked';
    p = await make('<w:t>a</w:t><w:tab/>', track);
    await new Range(p, 2, 2).insertOoxml(`<w:p xmlns:w="${W}"><w:r><w:t>x</w:t></w:r></w:p>`, 'Before');
    assert.equal(p.text, '[ax\t]', `${mode} insertOoxml beside a w:t: 1c298b4 put it at the run's start or end`);
    p = await make('<w:t>a</w:t><w:tab/>', track);
    await new Range(p, 2, 2).insertComment('c');
    assert.deepEqual(shapeOf(p).slice(1, 6), ['t', 'commentRangeStart', 'commentRangeEnd', 'commentReference', 'tab'], `${mode} insertComment beside a w:t`);
    p = await make('<w:t>a</w:t><w:tab/>', track);
    new Range(p, 2, 2).insertContentControl();
    assert.equal(shapeOf(p).filter((n) => n === 't' || n === 'tab' || n === 'sdt').join(' '), 't t sdt tab t', `${mode} insertContentControl beside a w:t`);
    // every item Office JS reads as a character, the text put at each boundary in turn
    p = await make('<w:br/><w:cr/><w:noBreakHyphen/><w:softHyphen/>', track);
    assert.equal(p.text, '[\v\r\u001e\u001f]');
    for (const at of [2, 4, 6]) new Range(p, at, at).insertText('x', 'Before');
    assert.equal(p.text, '[\vx\rx\u001ex\u001f]', mode);
  }
  // the run split between them keeps its properties on both pieces, and a font write on the middle item takes only it
  p = await make(TABS);
  p.p.content[1].value.rPr = (await parseWml('<w:r><w:rPr><w:i/></w:rPr></w:r>'))[0].value.rPr;
  new Range(p, 2, 2).insertText('x', 'Before');
  assert.deepEqual(p.p.content.map((r) => [r.value.content.map((i) => i.name.localPart).join('+'), Boolean(r.value.rPr?.i)]),
    [['t', false], ['tab', true], ['t', true], ['tab+tab', true], ['t', false]]);
  p = await make(TABS);
  new Range(p, 2, 3).font.bold = true;
  assert.deepEqual(p.p.content.map((r) => [r.value.content.map((i) => i.name.localPart).join('+'), Boolean(r.value.rPr?.b)]),
    [['t', false], ['tab', false], ['tab', true], ['tab', false], ['t', false]]);
});
