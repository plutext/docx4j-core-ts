// CR-002 section 41: pkg.styles.ensure falls back to Word's built-in styles as docx4j's KnownStyles.xml
// carries them, for an id its other sources lack (the editor's Markdown headings 5 and 6, the HTML code
// styles, Quote), with what each is based on and linked to, and without the list numbering the file
// left on the headings. And section 70: a built-in list style brings Word's list for it, from docx4j's
// KnownNumbering.xml, always at ids the document doesn't use (docx4j's CR-103, whose KnownStylesTest the
// list tests here follow).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { WordprocessingMLPackage, PlainText, Texts, unmarshalString } from '../dist/index.mjs';
import { KNOWN_NUMBERING_XML } from '../dist/parts/wml/knownNumbering.mjs';
import { plain } from './helpers.mjs';

const styleIn = (styles, id) => (styles.style ?? []).find((s) => s.styleId === id);

test('the known styles: the eleven the editor carries, and the rest of the 164, splice; what no source has still throws', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const eleven = ['Heading5', 'Heading6', 'Heading5Char', 'Heading6Char', 'Quote', 'QuoteChar', 'IntenseQuote', 'IntenseQuoteChar', 'ListParagraph', 'HTMLCode', 'HTMLPreformatted', 'HTMLPreformattedChar'];
  const added = await pkg.styles.ensure(eleven);
  assert.deepEqual([...added].sort(), [...eleven].sort());
  for (const id of ['Heading7', 'TOCHeading', 'BookTitle', 'ListBullet', 'Index1', 'TOC9', 'Bibliography']) assert.ok((await pkg.styles.ensure(id)).includes(id), id);
  assert.deepEqual(await pkg.styles.ensure('Subtitle'), [], 'a default the created document has already');
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  for (const id of [...eleven, 'Heading7', 'TOCHeading', 'BookTitle', 'ListBullet', 'Index1', 'TOC9', 'Bibliography', 'Subtitle']) assert.ok(styleIn(styles, id), id);
});

test('ensure splices a heading the defaults lack, with its linked character style, and without the file\'s w:numPr; the document then styles a paragraph with it, saved and reloaded', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const p = body.insertParagraph('A fifth-level heading', 'End');
  assert.deepEqual(await pkg.styles.ensure('Heading5'), ['Heading5Char', 'Heading5'], 'the linked style first, then the heading; Normal is there already');
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  const heading = styleIn(styles, 'Heading5');
  assert.equal(heading.name.val, 'heading 5');
  assert.equal(heading.basedOn.val, 'Normal');
  assert.equal(heading.link.val, 'Heading5Char');
  assert.equal(heading.pPr.numPr, undefined, 'the list numbering the file left on it is dropped');
  assert.equal(heading.pPr.outlineLvl.val, 4);
  assert.equal(heading.rPr.color.val, '243F60', 'the file\'s Heading 5: the major theme face in the accent colour');
  p.styleId = 'Heading5';
  assert.equal(p.style, 'Heading 5', 'the display name, as Office JS reports it');
  assert.deepEqual(await pkg.styles.ensure(['Heading5', 'Heading6']), ['Heading6Char', 'Heading6'], 'already there, nothing again');
  const again = await WordprocessingMLPackage.load(await pkg.save());
  const reloaded = (await again.getBody()).paragraphs[0];
  assert.equal(reloaded.styleId, 'Heading5');
  const xml = await again.getMainDocumentPart().styleDefinitionsPart.getXml();
  const spliced = /<w:style [^>]*w:styleId="Heading5"[^>]*>.*?<\/w:style>/s.exec(xml);
  assert.ok(spliced, 'the heading is in the saved part');
  assert.doesNotMatch(spliced[0], /<w:numPr>/, 'and carries no list');
});

test('the HTML code styles and Quote: a character style on the default paragraph font; a paragraph style with its Char; the document\'s own definition wins', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  assert.deepEqual(await pkg.styles.ensure(['HTMLCode', 'HTMLPreformatted', 'Quote']), ['HTMLCode', 'HTMLPreformattedChar', 'HTMLPreformatted', 'QuoteChar', 'Quote']);
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  assert.equal(styleIn(styles, 'HTMLCode').type, 'character');
  assert.equal(styleIn(styles, 'HTMLCode').basedOn.val, 'DefaultParagraphFont');
  assert.equal(styleIn(styles, 'Quote').name.val, 'Quote');
  // the document's own Quote stays as it is
  styleIn(styles, 'Quote').name.val = 'My Quote';
  assert.deepEqual(await pkg.styles.ensure('Quote'), []);
  assert.equal(styleIn(styles, 'Quote').name.val, 'My Quote');
  await assert.rejects(pkg.styles.ensure('NoSuchStyle'), /No definition to splice for the style NoSuchStyle: .*KnownStyles\.xml/);
});

// ---- the list styles (section 70)

const BULLETS = ['ListBullet', 'ListBullet2', 'ListBullet3', 'ListBullet4', 'ListBullet5'];
const NUMBERS = ['ListNumber', 'ListNumber2', 'ListNumber3', 'ListNumber4', 'ListNumber5'];
const LIST_STYLES = ['111111', '1ai', 'ArticleSection'];
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const stylesOf = async (pkg) => pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
const numIdOf = (styles, id) => styleIn(styles, id).pPr?.numPr?.numId?.val;
const labelled = async (pkg) => PlainText.of(await Texts.of(pkg, { list_labels: true })).trimEnd().split('\n');
/** The definition a list style names, by its numId and its w:num. */
const listOf = (numbering, styles, id) => {
  const num = numbering.num.find((n) => n.numId === numIdOf(styles, id));
  return numbering.abstractNum.find((a) => a.abstractNumId === num.abstractNumId.val);
};
/** createPackage() with a numbering part of the document's own, from the XML inside w:numbering. */
async function withNumbering(inner) {
  const pkg = await WordprocessingMLPackage.createPackage();
  await pkg.numbering.newList();
  pkg.numberingDefinitionsPart.setXml(`<w:numbering xmlns:w="${W}">${inner}</w:numbering>`);
  await pkg.refresh();
  return WordprocessingMLPackage.load(await pkg.save());
}

test('KnownNumbering.xml is docx4j\'s file, unedited (d517fc0d3)', () => {
  assert.equal(createHash('sha256').update(KNOWN_NUMBERING_XML).digest('hex'), '6184cc3ce8a2bf9ee63f58c466d65c139b34c0ca6d396b100b1a406184146029');
});

test('each of the 13 list styles brings Word\'s own list, saved and reloaded, and its paragraphs show their bullets and numbers', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  assert.equal(pkg.numberingDefinitionsPart, undefined);
  const all = [...BULLETS, ...NUMBERS, ...LIST_STYLES];
  const added = await pkg.styles.ensure(all);
  for (const id of all) assert.ok(added.includes(id), id);
  for (const id of [...BULLETS, ...NUMBERS]) for (const n of [1, 2]) body.insertParagraph(`${id} ${n}`, 'End').styleId = id;

  const again = await WordprocessingMLPackage.load(await pkg.save());
  const styles = await stylesOf(again);
  const numbering = await again.numberingDefinitionsPart.getContents();
  assert.equal(numbering.abstractNum.length, 13, 'the 13 and no others: a new numbering part has no default definitions');
  assert.equal(numbering.num.length, 13);
  assert.equal(new Set(all.map((id) => numIdOf(styles, id))).size, 13, 'a list each');
  const known = (await unmarshalString(KNOWN_NUMBERING_XML)).value.abstractNum;
  for (const id of all) {
    const list = listOf(numbering, styles, id);
    assert.equal(list.styleLink?.val ?? list.lvl[0].pStyle.val, id, `${id}: the list that names it`);
    const words = known.find((a) => (a.styleLink?.val ?? a.lvl[0].pStyle?.val) === id);
    assert.deepEqual(plain({ ...list, abstractNumId: 0 }), plain({ ...words, abstractNumId: 0 }), `${id}: Word's definition, its w:nsid too`);
  }

  const lines = await labelled(again);
  BULLETS.forEach((id, i) => assert.deepEqual(lines.slice(2 * i, 2 * i + 2), [`\uF0B7\t${id} 1`, `\uF0B7\t${id} 2`]));
  NUMBERS.forEach((id, i) => assert.deepEqual(lines.slice(10 + 2 * i, 12 + 2 * i), [`1.\t${id} 1`, `2.\t${id} 2`], 'each numbered from 1'));
  const second = (await again.getBody()).paragraphs.find((p) => p.styleId === 'ListBullet2');
  assert.equal(second.isListItem, true);
  assert.equal(second.leftIndent, 643 / 20, 'the indent is the list\'s');
  assert.equal(second.firstLineIndent, -18);
});

test('a list style never joins a list the document has, though it uses the very numId docx4j\'s file names', async () => {
  // docx4j's aListStyleBringsItsListAtTheNextFreeIds, on a document whose lists take numIds 1 to 13
  const own = Array.from({ length: 13 }, (_, i) => `<w:abstractNum w:abstractNumId="${i}"><w:nsid w:val="0000AB${String(i).padStart(2, '0')}"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum>`).join('')
    + Array.from({ length: 13 }, (_, i) => `<w:num w:numId="${i + 1}"><w:abstractNumId w:val="${i}"/></w:num>`).join('');
  const pkg = await withNumbering(own);
  const body = await pkg.getBody();
  const before = plain(await pkg.numberingDefinitionsPart.readContents());
  const mine = body.insertParagraph('the document\'s own list 4', 'End');
  mine.p.pPr = { ...(mine.p.pPr ?? {}), numPr: { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr', ilvl: { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr.Ilvl', val: 0 }, numId: { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr.NumId', val: 4 } } };
  assert.deepEqual(await pkg.styles.ensure(['ListBullet', 'ListNumber', 'Heading5']), ['ListBullet', 'ListNumber', 'Heading5Char', 'Heading5']);
  const styles = await stylesOf(pkg);
  assert.equal(numIdOf(styles, 'ListBullet'), 14);
  assert.equal(numIdOf(styles, 'ListNumber'), 15);
  assert.equal(styleIn(styles, 'Heading5').pPr.numPr, undefined, 'the heading named 3, a list this document has');
  const numbering = await pkg.numberingDefinitionsPart.getContents();
  assert.deepEqual(plain(numbering.abstractNum.slice(0, 13)), before.abstractNum, 'the document\'s own lists untouched');
  assert.deepEqual(plain(numbering.num.slice(0, 13)), before.num);
  for (const [text, id] of [['a bullet', 'ListBullet'], ['a number', 'ListNumber'], ['a heading', 'Heading5']]) body.insertParagraph(text, 'End').styleId = id;
  assert.deepEqual((await labelled(await WordprocessingMLPackage.load(await pkg.save()))).slice(-4), ['A)\tthe document\'s own list 4', '\uF0B7\ta bullet', '1.\ta number', 'a heading']);

  assert.deepEqual(await pkg.styles.ensure(['ListBullet', 'ListNumber']), [], 'once a document');
  assert.equal(numbering.num.length, 15);
});

test('a definition Word left behind when its style went is not joined, and its w:nsid not repeated', async () => {
  const pkg = await withNumbering('<w:abstractNum w:abstractNumId="3"><w:nsid w:val="ffffff89"/><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:pStyle w:val="ListBullet"/><w:lvlText w:val="-"/></w:lvl></w:abstractNum><w:num w:numId="9"><w:abstractNumId w:val="3"/></w:num>');
  await pkg.styles.ensure('ListBullet');
  const styles = await stylesOf(pkg);
  const numbering = await pkg.numberingDefinitionsPart.getContents();
  assert.equal(numIdOf(styles, 'ListBullet'), 10);
  const list = listOf(numbering, styles, 'ListBullet');
  assert.equal(list.abstractNumId, 4);
  assert.match(list.nsid.val, /^[0-9A-F]{8}$/);
  assert.notEqual(list.nsid.val, 'FFFFFF89');
  (await pkg.getBody()).insertParagraph('a bullet', 'End').styleId = 'ListBullet';
  assert.equal((await labelled(pkg)).at(-1), '\uF0B7\ta bullet', 'Word\'s bullet, not the leftover\'s');
});

test('TOC Heading keeps its numId 0, so it takes no number from a numbered Heading 1; Subtitle\'s level names no list', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  await pkg.styles.ensure('Heading1');
  const numId = Number(await pkg.numbering.newList());
  const styles = await stylesOf(pkg);
  styleIn(styles, 'Heading1').pPr.numPr = { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr', numId: { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr.NumId', val: numId } };
  assert.ok((await pkg.styles.ensure('TOCHeading')).includes('TOCHeading'));
  assert.equal(styleIn(styles, 'TOCHeading').basedOn.val, 'Heading1');
  assert.equal(numIdOf(styles, 'TOCHeading'), 0);
  const lists = (await pkg.numberingDefinitionsPart.getContents()).num.length;
  for (const [text, id] of [['one', 'Heading1'], ['Contents', 'TOCHeading'], ['two', 'Heading1'], ['a subtitle', 'Subtitle']]) body.insertParagraph(text, 'End').styleId = id;
  const again = await WordprocessingMLPackage.load(await pkg.save());
  assert.deepEqual((await labelled(again)).slice(-4), ['1.\tone', 'Contents', '2.\ttwo', 'a subtitle']);
  assert.equal((await again.numberingDefinitionsPart.getContents()).num.length, lists, 'and neither brought a list');
});

test('a list style added to one document is that document\'s own, and the lists the API adds afterwards take the next ids', async () => {
  const one = await WordprocessingMLPackage.createPackage();
  await one.styles.ensure('ListBullet');
  const first = await one.numberingDefinitionsPart.getContents();
  first.abstractNum[0].lvl[0].lvlText.val = 'changed';
  styleIn(await stylesOf(one), 'ListBullet').pPr.numPr.numId.val = 77;
  const two = await WordprocessingMLPackage.createPackage();
  await two.styles.ensure('ListBullet');
  assert.equal(numIdOf(await stylesOf(two), 'ListBullet'), 1);
  assert.equal((await two.numberingDefinitionsPart.getContents()).abstractNum[0].lvl[0].lvlText.val, '\uF0B7');
  assert.equal(await two.numbering.newList(), '2');
});

test('where the numbering part can\'t be read, a list style is refused and nothing is changed', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  await pkg.numbering.newList();
  pkg.numberingDefinitionsPart.setXml('<w:numbering xmlns:w="' + W + '"><w:abstractNum></w:numbering>');
  const before = plain(await pkg.getMainDocumentPart().styleDefinitionsPart.readContents());
  await assert.rejects(pkg.styles.ensure(['Quote', 'ListBullet']));
  assert.deepEqual(plain(await pkg.getMainDocumentPart().styleDefinitionsPart.readContents()), before);
  assert.deepEqual(await pkg.styles.ensure('Quote'), ['QuoteChar', 'Quote'], 'a style with no list needs no numbering part');
});
