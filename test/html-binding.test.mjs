// CR-005 section 8.2: escaped XHTML bound through the tag's od:xpath entry, converted by the html
// module and written as the control's content; no w:dataBinding is involved.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseHTML } from 'linkedom';
import { WordprocessingMLPackage, tagParamsOf, xpathsEntriesOf, Namespaces } from '../dist/index.mjs';
import { fixture } from './helpers.mjs';

const parser = (html) => parseHTML(html).document;
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const escape = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** A new document with one control bound to a data node holding `markup`, escaped, through an XPaths entry x1. */
async function template(markup, { run = false, entry = 'x1' } = {}) {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  const p = body.insertParagraph('placeholder', 'End');
  // A run-level control is made over a text range (a paragraph's own insertContentControl wraps the paragraph, as Office JS's does).
  const control = run ? body.search('placeholder')[0].insertContentControl('RichText') : body.insertContentControl('RichText');
  const data = pkg.customXmlParts.add(`<data><body>${escape(markup)}</body><other>x</other></data>`);
  pkg.customXmlParts.add(`<xpaths xmlns="http://opendope.org/xpaths"><xpath id="x1"><dataBinding storeItemID="${data.id}" xpath="/data/body" prefixMappings=""/></xpath></xpaths>`);
  control.tag = `od:xpath=${entry}&od:ContentType=application/xhtml+xml`;
  return { pkg, body, control };
}

test('the XPaths part\'s binding attributes are the schema\'s unqualified ones; the w:-qualified form of the first check files is read too', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const unqualified = pkg.customXmlParts.add('<xpaths xmlns="http://opendope.org/xpaths"><xpath id="u"><dataBinding storeItemID="{11111111-1111-1111-1111-111111111111}" xpath="/a/b" prefixMappings="xmlns:ns0=\'urn:x\'"/></xpath></xpaths>');
  await pkg.customXmlParts.load();
  const entries = xpathsEntriesOf(pkg.customXmlParts);
  assert.deepEqual(entries.get('u'), { id: 'u', storeItemID: '{11111111-1111-1111-1111-111111111111}', xpath: '/a/b', prefixMappings: "xmlns:ns0='urn:x'" });
  pkg.customXmlParts.removePart(unqualified);
  pkg.customXmlParts.add(`<xpaths xmlns="http://opendope.org/xpaths"><xpath id="q"><dataBinding xmlns:w="${W}" w:storeItemID="{22222222-2222-2222-2222-222222222222}" w:xpath="/c/d" w:prefixMappings=""/></xpath></xpaths>`);
  await pkg.customXmlParts.load();
  assert.deepEqual(xpathsEntriesOf(pkg.customXmlParts).get('q'), { id: 'q', storeItemID: '{22222222-2222-2222-2222-222222222222}', xpath: '/c/d', prefixMappings: '' });
});

test('the tag and the XPaths part are read', async () => {
  assert.deepEqual([...tagParamsOf('od:xpath=x1&od:ContentType=application/xhtml+xml')], [['od:xpath', 'x1'], ['od:ContentType', 'application/xhtml+xml']]);
  const { pkg } = await template('<p>x</p>');
  const entries = xpathsEntriesOf(pkg.customXmlParts);
  assert.equal(entries.size, 1);
  assert.equal(entries.get('x1').xpath, '/data/body');
  assert.ok(entries.get('x1').storeItemID.length > 10);
});

test('a block-level control takes the markup\'s blocks: a heading in its style, bold, a link in Word\'s look with its relationship, a list with a definition; saved and reloaded; no data binding', async () => {
  const markup = '<h1>Title</h1><p>Hello <b>bold</b> and <a href="https://example.org/x">a link</a>.</p><ul><li>one</li><li>two</li></ul>';
  const { pkg, control } = await template(markup);
  assert.equal(control.xmlMapping.isMapped, false);
  const result = await pkg.customXmlParts.applyBindings({ html: { parser } });
  assert.equal(result.bound, 1);
  assert.equal(result.updated, 1);
  assert.equal(result.skipped, 0);
  assert.equal(result.notes, undefined);
  const texts = control.paragraphs.map((p) => p.text);
  assert.deepEqual(texts, ['Title', 'Hello bold and a link.', 'one', 'two']);
  assert.equal(control.paragraphs[0].style, 'Heading 1');
  assert.ok(control.paragraphs[2].listItem, 'the list paragraph is numbered');
  assert.equal(control.paragraphs[2].listItem.level, 0);
  const again = await WordprocessingMLPackage.load(await pkg.save());
  const main = again.getMainDocumentPart();
  const body = await main.getBody();
  const bound = body.contentControls[0];
  assert.equal(bound.tag, 'od:xpath=x1&od:ContentType=application/xhtml+xml');
  assert.deepEqual(bound.paragraphs.map((p) => p.text), texts);
  const xml = await main.getXml();
  assert.match(xml, /<w:hyperlink r:id="rId\d+"><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t>a link<\/w:t><\/w:r><\/w:hyperlink>/);
  assert.match(xml, /<w:pStyle w:val="Heading1"\/>/);
  assert.match(xml, /<w:b\/>/);
  assert.doesNotMatch(xml, /w:dataBinding/);
  const rels = await main.getRelationshipsPart().getXml();
  assert.match(rels, /<Relationship [^>]*Target="https:\/\/example.org\/x"[^>]*\/>/);
  assert.match(rels, /<Relationship [^>]*TargetMode="External"[^>]*Type="[^"]*\/hyperlink"/);
  assert.ok(Namespaces.HYPERLINK);
});

test('in a table cell, markup ending in a table leaves the cell ending with a paragraph after the control, docx4j\'s repair (CR-002 section 55)', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  const cell = body.insertTable(1, 1, 'End').getCell(0, 0);
  const control = cell.body.insertContentControl('RichText');
  const data = pkg.customXmlParts.add(`<data><body>${escape('<p>Before</p><table><tr><td>in</td></tr></table>')}</body></data>`);
  pkg.customXmlParts.add(`<xpaths xmlns="http://opendope.org/xpaths"><xpath id="x1"><dataBinding storeItemID="${data.id}" xpath="/data/body" prefixMappings=""/></xpath></xpaths>`);
  control.tag = 'od:xpath=x1&od:ContentType=application/xhtml+xml';
  const result = await pkg.customXmlParts.applyBindings({ html: { parser } });
  assert.equal(result.updated, 1);
  const tc = body.tables[0].getCell(0, 0).body.content;
  assert.deepEqual(tc.map((el) => el.name.localPart), ['sdt', 'p']);
  assert.deepEqual(tc[0].value.sdtContent.content.map((el) => el.name.localPart), ['p', 'tbl']);
});

/** A table of two rows, its second row, its first cell or both its cells in a tagged control, by row- or cell-level markup. */
async function inTable(round, markup) {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  const sdt = (content) => `<w:sdt><w:sdtPr><w:tag w:val="od:xpath=x1&amp;od:ContentType=application/xhtml+xml"/><w:id w:val="7"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const tc = (text) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const row = { row: sdt(`<w:tr>${tc('A')}${tc('B')}</w:tr>`), cell: `<w:tr>${sdt(tc('A'))}${tc('B')}</w:tr>`, cells: `<w:tr>${sdt(tc('A') + tc('B'))}</w:tr>` }[round];
  await body.insertXml(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${tc('HA')}${tc('HB')}</w:tr>${row}</w:tbl>`, 'Start');
  const data = pkg.customXmlParts.add(`<data><body>${escape(markup)}</body></data>`);
  pkg.customXmlParts.add(`<xpaths xmlns="http://opendope.org/xpaths"><xpath id="x1"><dataBinding storeItemID="${data.id}" xpath="/data/body" prefixMappings=""/></xpath></xpaths>`);
  return { pkg, body };
}

test('XHTML in a control round a cell goes into the cell, its properties kept, docx4j\'s applyImportedContent; round a row it is left, with a note, nothing made for it (CR-002 section 73)', async () => {
  const markup = '<p>One</p><ul><li>two</li></ul><table><tr><td>in</td></tr></table>';
  for (const round of ['cell', 'cells']) {
    const { pkg, body } = await inTable(round, markup);
    const result = await pkg.customXmlParts.applyBindings({ html: { parser } });
    assert.deepEqual([result.bound, result.updated], [1, 1], round);
    const control = body.contentControls[0];
    assert.deepEqual(control.sdt.sdtContent.content.map((el) => el.name.localPart), round === 'cell' ? ['tc'] : ['tc', 'tc']);
    const again = await WordprocessingMLPackage.load(await pkg.save());
    const table = (await again.getBody()).tables[0];
    const cell = table.getCell(1, 0);
    assert.deepEqual(cell.body.content.map((el) => el.name.localPart), ['p', 'p', 'tbl', 'p'], round);   // a cell ends with a paragraph
    assert.deepEqual(cell.paragraphs.slice(0, 2).map((p) => p.text), ['One', 'two']);
    assert.equal(cell.shadingColor, '#FFFF00');
    assert.equal(table.getCell(1, 1).value, 'B');
  }
  const { pkg, body } = await inTable('row', markup);
  const main = pkg.getMainDocumentPart();
  const before = await main.getXml();
  const lists = main.numberingDefinitionsPart;
  const result = await pkg.customXmlParts.applyBindings({ html: { parser } });
  assert.deepEqual({ ...result, notes: result.notes.length }, { bound: 1, updated: 0, skipped: 1, notes: 1 });
  assert.match(result.notes[0], /XHTML in a row-level control is left/);
  assert.equal(await main.getXml(), before);
  assert.equal(main.numberingDefinitionsPart, lists);
  assert.deepEqual(body.tables[0].values[1], ['A', 'B']);
});

test('markup holding two tables in a row is written with an empty paragraph between them, so Word keeps them two (CR-038)', async () => {
  const { pkg, control } = await template('<table><tr><td>a</td></tr></table><table><tr><td>b</td></tr></table>');
  const result = await pkg.customXmlParts.applyBindings({ html: { parser } });
  assert.equal(result.updated, 1);
  const content = control.sdt.sdtContent.content;
  assert.deepEqual(content.map((el) => el.name.localPart), ['tbl', 'p', 'tbl']);
  assert.equal(content[1].value.content?.length ?? 0, 0);
  const again = await WordprocessingMLPackage.load(await pkg.save());
  const sdt = (await again.getBody()).content.find((el) => el.name.localPart === 'sdt');
  assert.deepEqual(sdt.value.sdtContent.content.map((el) => el.name.localPart), ['tbl', 'p', 'tbl']);
});

test('a control after a table, bound to markup starting with a table, adds nothing outside itself: the control keeps the two apart (CR-038)', async () => {
  // docx4j-markdown's tableImportedAfterABodyEndingInATable writes a paragraph at the body's end; here the markup goes
  // into the control, and a content control around either table keeps them apart in Word (docx4j CR-098 section 1)
  const { pkg, body, control } = await template('<table><tr><td>b</td></tr></table>');
  body.insertTable(1, 1, 'Start');
  await pkg.customXmlParts.applyBindings({ html: { parser } });
  const blocks = body.content.map((el) => el.name.localPart);
  assert.deepEqual(blocks.slice(0, 2), ['tbl', 'sdt']);
  assert.deepEqual(control.sdt.sdtContent.content.map((el) => el.name.localPart), ['tbl']);
});

test('a run-level control takes the first paragraph\'s inline content; the blocks after it are noted', async () => {
  const { pkg, body, control } = await template('<p>First <i>one</i></p><p>Second</p><table><tr><td>c</td></tr></table>', { run: true });
  const before = body.paragraphs.length;
  const result = await pkg.customXmlParts.applyBindings({ html: { parser } });
  assert.equal(result.updated, 1);
  assert.equal(control.text, 'First one');
  assert.equal(body.paragraphs.length, before);
  assert.ok(result.notes.some((n) => /blocks after the first, in a run-level control \(2\)/.test(n)), JSON.stringify(result.notes));
  const again = await WordprocessingMLPackage.load(await pkg.save());
  assert.equal((await again.getBody()).contentControls[0].text, 'First one');
});

test('left and noted: an entry the XPaths part lacks; no parser where the runtime has no DOMParser', async () => {
  const missing = await template('<p>x</p>', { entry: 'x9' });
  const r1 = await missing.pkg.customXmlParts.applyBindings({ html: { parser } });
  assert.equal(r1.skipped, 1);
  assert.match(r1.notes[0], /od:xpath=x9: no such entry/);
  const bare = await template('<p>x</p>');
  const r2 = await bare.pkg.customXmlParts.applyBindings();
  assert.equal(r2.skipped, 1);
  assert.match(r2.notes[0], /needs an HTML parser/);
  assert.equal(bare.control.text, 'placeholder');
});

test('Word check 37 (2026-10-08): both Words keep the XHTML-bound controls, their content and tags, and add no w:dataBinding', async () => {
  for (const name of ['37b-word2010.docx', '37b-bound-word15.docx']) {
    const pkg = await WordprocessingMLPackage.load(await fixture(`check37/${name}`));
    const main = pkg.getMainDocumentPart();
    const controls = (await main.getBody()).contentControls;
    assert.equal(controls.length, 3, name);
    const block = controls.find((c) => c.tag === 'od:xpath=x1&od:ContentType=application/xhtml+xml');
    assert.deepEqual(block.paragraphs.map((p) => p.text).slice(0, 2), ['Delivery terms', 'Goods are delivered within 14 days of the order, see the terms.'], name);
    assert.equal(block.paragraphs[0].style, 'Heading 1', name);
    assert.equal(block.tables.length, 1, name);
    const inline = controls.find((c) => c.tag === 'od:xpath=x2&od:ContentType=application/xhtml+xml');
    assert.equal(inline.text, 'First paragraph in italics', name);
    const xml = await main.getXml();
    assert.equal((xml.match(/w:dataBinding/g) ?? []).length, 1, `${name}: the text-bound control's binding alone`);
  }
});
