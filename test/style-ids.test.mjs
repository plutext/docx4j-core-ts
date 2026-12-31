// CR-002 section 72: pkg.styles.ensure in a document that has Word's built-in styles under other ids, as German Word
// writes them. It added a second Normal, Default Paragraph Font or Normal Table beside the document's own, which Word
// takes for the whole document (docx4j's round styleids-w1). docx4j's `ActivateStyleOtherIdsTest` mirrored on its five
// documents (style-ids/, with a SHA-1 manifest), its Word rounds styleids-w2 and styleids-w3, every built-in on a file of German Word's,
// what else adds styles, and the ids chosen for the lists that list styles bring.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, MarkdownExporter } from '../dist/index.mjs';
import { KNOWN_STYLES_XML } from '../dist/parts/wml/knownStyles.mjs';
import { styleSources } from '../dist/model/content/builtInStyles.mjs';
import { plain } from './helpers.mjs';

const dir = new URL('style-ids/', import.meta.url);
const read = async (name) => new Uint8Array(await readFile(new URL(name, dir)));
const load = async (name) => WordprocessingMLPackage.load(await read(name));
const stylesPart = (pkg) => pkg.getMainDocumentPart().styleDefinitionsPart;
const stylesOf = async (pkg) => (await stylesPart(pkg).readContents()).style;
const styleOf = async (pkg, id) => (await stylesOf(pkg)).find((s) => s.styleId === id);
const refs = (s) => [s.styleId, s.basedOn?.val, s.link?.val, s.next?.val];
const stylesXml = (docx) => strFromU8(unzipSync(docx)['word/styles.xml']);
const KNOWN_IDS = [...KNOWN_STYLES_XML.matchAll(/w:styleId="([^"]+)"/g)].map((m) => m[1]);

/** b0-german.docx with styles of its own before `</w:styles>`, or, with `edit`, its styles part changed. */
async function german(more, edit = (xml) => xml) {
  const entries = unzipSync(await read('b0-german.docx'));
  entries['word/styles.xml'] = strToU8(edit(strFromU8(entries['word/styles.xml'])).replace('</w:styles>', `${more}</w:styles>`));
  return WordprocessingMLPackage.load(zipSync(entries));
}

/** The one default of each type, and nothing an added style names missing. */
function assertSound(styles, before, label) {
  const ids = new Set(styles.map((s) => s.styleId));
  assert.equal(ids.size, styles.length, `${label}: an id given twice`);
  assert.deepEqual(plain(styles.slice(0, before.length)), plain(before), `${label}: the document's own styles, as they were`);
  for (const s of styles.slice(before.length)) {
    for (const [name, ref] of [['basedOn', s.basedOn], ['link', s.link]]) {
      if (ref !== undefined) assert.ok(ids.has(ref.val), `${label}: ${s.styleId}'s w:${name} names ${ref.val}, which is no style here`);
    }
    // a style beside another of its type and name says the same as it
    const twin = before.find((b) => b.type === s.type && b.name.val.toLowerCase() === s.name.val.toLowerCase());
    if (twin === undefined) assert.notEqual(s._default, true, `${label}: a second default ${s.type} style, ${s.styleId}`);
    else assert.deepEqual(plain({ ...s, styleId: '' }), plain({ ...twin, styleId: '' }), `${label}: ${s.styleId} beside ${twin.styleId}`);
  }
}

test('the documents are docx4j\'s, this package\'s and Word\'s', async () => {
  const { files } = JSON.parse(await readFile(new URL('manifest.json', dir), 'utf8'));
  assert.equal(files.length, 29);
  for (const { name, sha1 } of files) assert.equal(createHash('sha1').update(await read(name)).digest('hex'), sha1, name);
});

// ---- docx4j's ActivateStyleOtherIdsTest

test('idFor: the id the document has the style under, with nothing added and the styles part untouched', async () => {
  const pkg = await load('b0-german.docx');
  assert.equal(await pkg.styles.idFor('Heading2'), 'berschrift2');
  assert.equal(await pkg.styles.idFor('Normal'), 'Standard');
  assert.equal(await pkg.styles.idFor('NoList'), 'KeineListe');
  assert.equal(await pkg.styles.idFor('Heading2Char'), 'berschrift2Zchn', 'its name is German ("Überschrift 2 Zchn"): found through the heading it is linked to');
  assert.equal(await pkg.styles.idFor('berschrift2'), 'berschrift2', 'an id of the document\'s own');
  assert.equal(await pkg.styles.idFor('Heading3'), undefined);
  assert.equal(await pkg.styles.idFor('Heading3Char'), undefined);
  assert.equal(await pkg.styles.idFor('NoSuchStyle'), undefined);
  assert.equal(stylesPart(pkg).isUnmarshalled, false);
  assert.equal(stylesXml(await pkg.save()), stylesXml(await read('b0-german.docx')));

  const english = await WordprocessingMLPackage.createPackage();
  assert.equal(await english.styles.idFor('Heading2'), 'Heading2');
  assert.equal(await english.styles.idFor('Quote'), undefined);
});

test('ensure gives the document\'s own definition under the id asked for, once', async () => {
  const pkg = await load('b0-german.docx');
  const before = await stylesOf(pkg);
  assert.deepEqual(await pkg.styles.ensure('Heading2'), ['Heading2']);
  const styles = await stylesOf(pkg);
  assertSound(styles, before, 'Heading2');
  assert.deepEqual(plain(await styleOf(pkg, 'Heading2')), { ...plain(await styleOf(pkg, 'berschrift2')), styleId: 'Heading2' });
  assert.deepEqual(await pkg.styles.ensure('Heading2'), []);
  assert.equal(styles.length, before.length + 1);
  assert.equal((await styleOf(pkg, 'berschrift2')).rPr.color.val, 'C00000');
  (await styleOf(pkg, 'Heading2')).rPr.color.val = '000000';
  assert.equal((await styleOf(pkg, 'berschrift2')).rPr.color.val, 'C00000', 'a copy, not the same object');
});

test('what an added style is based on, linked to and followed by is the document\'s own', async () => {
  const pkg = await load('b0-german.docx');
  const before = await stylesOf(pkg);
  assert.deepEqual(await pkg.styles.ensure('TableGrid'), ['TableGrid']);
  assert.deepEqual(await pkg.styles.ensure('Heading3'), ['Heading3Char', 'Heading3']);
  assertSound(await stylesOf(pkg), before, 'TableGrid and Heading3');
  assert.deepEqual(refs(await styleOf(pkg, 'TableGrid')), ['TableGrid', 'NormaleTabelle', undefined, undefined]);
  assert.deepEqual(refs(await styleOf(pkg, 'Heading3')), ['Heading3', 'Standard', 'Heading3Char', 'Standard']);
  assert.deepEqual(refs(await styleOf(pkg, 'Heading3Char')), ['Heading3Char', 'Absatz-Standardschriftart', 'Heading3', undefined]);
});

test('the name in another case, or with aliases after a comma', async () => {
  const other = await load('p1-case.docx');
  assert.equal(await other.styles.idFor('Heading2'), 'X2', '"Heading 2"');
  assert.equal(await other.styles.idFor('Caption'), 'XC');
  const aliases = await load('p3-comma-and-aliases.docx');
  assert.equal(await aliases.styles.idFor('Heading2'), 'X2', '"heading 2,h2"');
  assert.equal(await aliases.styles.idFor('Heading3'), 'X3');
  // a style that has the name outright comes before one that has it with aliases
  const both = await german('<w:style w:type="paragraph" w:styleId="Y"><w:name w:val="heading 2,h2"/></w:style>');
  assert.equal(await both.styles.idFor('Heading2'), 'berschrift2');
});

test('a style of the name but of another type is another style, and so is a custom one', async () => {
  const pkg = await load('p4-another-type.docx');
  const before = await stylesOf(pkg);
  assert.equal(await pkg.styles.idFor('Heading2'), undefined, 'a character style is called "heading 2"');
  assert.deepEqual(await pkg.styles.ensure('Heading2'), ['Heading2Char', 'Heading2']);
  assert.equal((await stylesOf(pkg)).length, before.length + 2);
  assert.equal((await styleOf(pkg, 'Heading2')).basedOn.val, 'Standard');

  const custom = await german('<w:style w:type="paragraph" w:customStyle="1" w:styleId="Zitat"><w:name w:val="Quote"/></w:style>');
  assert.equal(await custom.styles.idFor('Quote'), undefined, 'Word\'s Quote isn\'t a custom style of the name');
  // but one that has the built-in's id too is what the document uses for it
  const same = await german('<w:style w:type="paragraph" w:customStyle="1" w:styleId="Quote"><w:name w:val="Quote"/></w:style>');
  assert.equal(await same.styles.idFor('Quote'), 'Quote');
  // the linked character styles are custom in Word's own files
  const chars = await german('<w:style w:type="character" w:customStyle="1" w:styleId="QC"><w:name w:val="Quote Char"/></w:style>');
  assert.equal(await chars.styles.idFor('QuoteChar'), 'QC');
  const nameless = await german('<w:style w:type="paragraph" w:styleId="Quote"/>');
  assert.equal(await nameless.styles.idFor('Quote'), 'Quote');
});

test('an id that belongs to another style: left alone when it is asked for, and stepped past where an added style needs it', async () => {
  const pkg = await load('q4-id-taken.docx');
  assert.deepEqual(await pkg.styles.ensure('Heading2'), [], 'an id the document has is that style, "My Heading"');
  assert.equal(await pkg.styles.idFor('Heading2'), 'Heading21', 'and its heading 2 is another: docx4j\'s activateStyleForId says Heading2 here');

  const named = (type, id, name) => `<w:style w:type="${type}" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/></w:style>`;
  const noTable = (xml) => xml.replace(/<w:style w:type="table".*?<\/w:style>/s, '');
  const table = await german(named('table', 'TableNormal', 'My Table') + named('character', 'QuoteChar', 'My Chars'), noTable);
  assert.deepEqual(await table.styles.ensure(['TableGrid', 'Quote']), ['TableGrid', 'QuoteChar1', 'Quote'], 'Normal Table isn\'t added: it would change every table that names no style (CR-042 section 3.2)');
  assert.equal((await styleOf(table, 'TableGrid')).basedOn, undefined, 'and never "My Table", which has its id');
  assert.equal((await styleOf(table, 'Quote')).link.val, 'QuoteChar1');
  assert.equal((await styleOf(table, 'QuoteChar1')).link.val, 'Quote');

  // Body Text 2's id is never given to Body Text
  const taken = await german(named('paragraph', 'BodyText', 'A') + named('paragraph', 'BodyText1', 'B'));
  assert.deepEqual((await taken.styles.ensure('BodyTextFirstIndent')).filter((id) => /^BodyText\d+$/.test(id)), ['BodyText4']);
  assert.equal((await styleOf(taken, 'BodyTextFirstIndent')).basedOn.val, 'BodyText4');
});

test('of two styles of one built-in name the later is taken, whose definition Word uses for both', async () => {
  const pkg = await german('<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:color w:val="0000FF"/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="b"><w:name w:val="heading 2"/><w:rPr><w:color w:val="00FF00"/></w:rPr></w:style>');
  assert.equal(await pkg.styles.idFor('Normal'), 'Normal');
  await pkg.styles.ensure(['Heading2', 'Quote']);
  assert.equal((await styleOf(pkg, 'Heading2')).rPr.color.val, '00FF00');
  assert.equal((await styleOf(pkg, 'Quote')).basedOn.val, 'Normal');
});

test('a default style under a name of its own is what an added style is based on', async () => {
  const pkg = await german('', (xml) => xml.replace('<w:name w:val="Normal"/>', '<w:name w:val="Fließtext"/>'));
  assert.equal(await pkg.styles.idFor('Normal'), 'Standard');
  await pkg.styles.ensure('Quote');
  assert.equal((await styleOf(pkg, 'Quote')).basedOn.val, 'Standard');
  assert.equal(await styleOf(pkg, 'Normal'), undefined);
});

test('a style the document is based on without defining it: what is added under its id is never based on itself', async () => {
  // pandoc's: the default table style is "Table", w:basedOn TableNormal, which its styles part lacks
  const pandoc = async () => WordprocessingMLPackage.load(await readFile(new URL('fixtures/onoff/pandoc-code.docx', import.meta.url)));
  const grid = await pandoc();
  assert.deepEqual(await grid.styles.ensure('TableGrid'), ['TableGrid']);
  assert.equal((await styleOf(grid, 'TableGrid')).basedOn.val, 'Table', 'the document\'s default table style, and no second default');
  const pkg = await pandoc();
  assert.deepEqual(await pkg.styles.ensure(['TableNormal', 'TableGrid']), ['TableNormal', 'TableGrid']);
  assert.deepEqual(plain(await styleOf(pkg, 'TableNormal')), (({ basedOn, ...rest }) => ({ ...rest, styleId: 'TableNormal' }))(plain(await styleOf(pkg, 'Table'))));
  assert.equal((await styleOf(pkg, 'Table')).basedOn.val, 'TableNormal');

  // and at one remove: Quote on the document's default, which is based on Quote
  const loop = await german('', (xml) => xml.replace('<w:name w:val="Normal"/>', '<w:name w:val="Normal"/><w:basedOn w:val="Quote"/>'));
  await loop.styles.ensure('Quote');
  assert.equal((await styleOf(loop, 'Quote')).basedOn, undefined);
  // a loop of the document's own is left to it, and doesn't stop the call
  const own = await german('', (xml) => xml.replace('<w:name w:val="Normal"/>', '<w:name w:val="Normal"/><w:basedOn w:val="Standard"/>'));
  await own.styles.ensure('Quote');
  assert.equal((await styleOf(own, 'Quote')).basedOn.val, 'Standard');
});

// ---- every built-in

test('each of the 164 built-ins, and all of them at once, leave one default of each type and nothing dangling', async () => {
  assert.equal(KNOWN_IDS.length, 164);
  for (const name of ['b0-german.docx', 'german-word2019.docx']) {
    const before = await stylesOf(await load(name));
    for (const id of KNOWN_IDS) {
      const pkg = await load(name);
      const here = await pkg.styles.idFor(id);
      const added = await pkg.styles.ensure(id);
      if (before.some((s) => s.styleId === id)) assert.deepEqual(added, [], id);
      else if (here !== undefined) assert.deepEqual(added, [id], `${name}: ${id} is ${here}`);
      else assert.equal(added.at(-1), id);
      assertSound(await stylesOf(pkg), before, `${name}: ${id}`);
    }
    const pkg = await load(name);
    await pkg.styles.ensure(KNOWN_IDS);
    const styles = await stylesOf(pkg);
    for (const id of KNOWN_IDS) assert.ok(styles.some((s) => s.styleId === id), id);
    assertSound(styles, before, `${name}: all`);
    const again = await WordprocessingMLPackage.load(await pkg.save());
    assert.deepEqual(plain(await stylesOf(again)), plain(styles), `${name}: saved and reloaded`);
  }
});

test('in a document with the English ids every built-in is added as it is defined, naming what it always named', async () => {
  const { byId } = await styleSources();
  const pkg = await WordprocessingMLPackage.createPackage();
  const before = await stylesOf(pkg);
  assert.deepEqual(await pkg.styles.ensure('Quote'), ['QuoteChar', 'Quote']);
  await pkg.styles.ensure(KNOWN_IDS);
  const styles = await stylesOf(pkg);
  assert.equal(styles.length, new Set([...before.map((s) => s.styleId), ...KNOWN_IDS]).size);
  for (const s of styles.slice(before.length)) assert.deepEqual(refs(s), refs(byId.get(s.styleId)));
});

// ---- Word

/** Each paragraph's look, as this package reads it. */
const looks = async (pkg) => {
  await pkg.getPropertyResolver();
  return (await pkg.getBody()).paragraphs.map((p) => [p.text, p.font.name, p.font.size, p.font.color, p.outlineLevel, p.spaceAfter, p.leftIndent]);
};

test('what ensure adds is what docx4j added, which Word 365 opened with the document\'s own text as it was', async () => {
  const own = await looks(await load('b0-german.docx'));
  for (const [name, ids, added] of [
    ['f2-docx4j-tablegrid', ['TableGrid'], ['TableGrid']],
    ['f3-english-id', ['Heading2'], ['Heading2']],
    ['f4-new-styles', ['Heading3', 'ListBullet'], ['Heading3Char', 'Heading3', 'ListBullet']],
  ]) {
    const pkg = await load('b0-german.docx');
    assert.deepEqual(await pkg.styles.ensure(ids), added, name);
    const theirs = await load(`word/${name}.docx`);
    const byId = (styles) => styles.map(refs).sort((a, b) => (a[0] < b[0] ? -1 : 1));
    assert.deepEqual(byId(await stylesOf(pkg)), byId(await stylesOf(theirs)), `${name}: the same ids, based on, linked to and followed by the same`);
    const word = await looks(await load(`word/${name}.word.docx`));
    const ours = await looks(await WordprocessingMLPackage.load(await pkg.save()));
    assert.deepEqual(ours, own, `${name}: nothing the document has looks different`);
    assert.deepEqual(word.slice(0, own.length), own, `${name}: nor in Word's save of docx4j's`);
  }
  // and the document's heading, asked for by its English id, is that heading
  const pkg = await load('b0-german.docx');
  await pkg.styles.ensure('Heading2');
  (await pkg.getBody()).insertParagraph('x', 'End').styleId = 'Heading2';
  const word = await looks(await load('word/f3-english-id.word.docx'));
  const [ours, theirs] = [await looks(pkg), word].map((all) => all.at(-1).slice(1));
  assert.deepEqual(ours, theirs);
  assert.equal(ours[2], '#C00000');
});

// ---- what else adds styles

test('the synchronous writers\' styles, ensured on save, go in beside the document\'s own', async () => {
  const pkg = await load('b0-german.docx');
  const before = await stylesOf(pkg);
  const own = await looks(pkg);
  const body = await pkg.getBody();
  body.insertTable(1, 1, 'End', [['cell']]);
  const link = body.insertParagraph('a link', 'End');
  link.getRange().hyperlink = 'https://example.com/';
  body.insertParagraph('', 'End').getRange('End').insertContentControl('PlainText').placeholderText = 'Type here';
  const [section] = await pkg.getSections();
  section.getHeader('Primary').insertParagraph('head', 'End');
  const again = await WordprocessingMLPackage.load(await pkg.save());
  const styles = await stylesOf(again);
  assertSound(styles, before, 'the writers');
  const added = styles.slice(before.length).map((s) => s.styleId);
  for (const id of ['TableGrid', 'Hyperlink', 'PlaceholderText', 'Header']) assert.ok(added.includes(id), id);
  assert.deepEqual((await looks(again)).slice(0, own.length), own);
});

test('a comment\'s two styles: based on the document\'s own, or copies of its own', async () => {
  const pkg = await load('b0-german.docx');
  const before = await stylesOf(pkg);
  await (await pkg.getBody()).paragraphs[0].getRange().insertComment('a comment');
  assertSound(await stylesOf(pkg), before, 'a comment');
  assert.deepEqual(refs(await styleOf(pkg, 'CommentText')), ['CommentText', 'Standard', undefined, undefined]);
  assert.deepEqual(refs(await styleOf(pkg, 'CommentReference')), ['CommentReference', 'Absatz-Standardschriftart', undefined, undefined]);
  assert.equal((await stylesOf(pkg)).length, before.length + 2);

  const has = await german('<w:style w:type="paragraph" w:styleId="Kommentartext"><w:name w:val="annotation text"/><w:basedOn w:val="Standard"/><w:rPr><w:color w:val="123456"/></w:rPr></w:style>'
    + '<w:style w:type="character" w:styleId="Kommentarzeichen"><w:name w:val="annotation reference"/><w:basedOn w:val="Absatz-Standardschriftart"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>');
  const own = await stylesOf(has);
  await (await has.getBody()).paragraphs[0].getRange().insertComment('a comment');
  assertSound(await stylesOf(has), own, 'a comment in a document with the styles');
  assert.equal((await styleOf(has, 'CommentText')).rPr.color.val, '123456');

  // neither base is added where the document has none, as before
  const bare = await german('', (xml) => xml.replace(/<w:style .*<\/w:style>/s, ''));
  await (await bare.getBody()).paragraphs[0].getRange().insertComment('a comment');
  assert.deepEqual((await stylesOf(bare)).map(refs), [['CommentText', 'Normal', undefined, undefined], ['CommentReference', 'DefaultParagraphFont', undefined, undefined]]);
});

// ---- the lists

/** The German document with a List Bullet of its own, `Aufzhlungszeichen`, whose list level names it. */
async function withOwnListBullet() {
  const pkg = await load('b0-german.docx');
  await pkg.styles.ensure('ListBullet');
  const styles = await stylesPart(pkg).getContents();
  styles.style.find((s) => s.styleId === 'ListBullet').styleId = 'Aufzhlungszeichen';
  (await pkg.numberingDefinitionsPart.getContents()).abstractNum[0].lvl[0].pStyle.val = 'Aufzhlungszeichen';
  return WordprocessingMLPackage.load(await pkg.save());
}
const labelled = async (pkg) => PlainText.of(await Texts.of(pkg, { list_labels: true })).trimEnd().split('\n');

test('a list style the document has under another id is copied with its list, and a paragraph in either shows the bullet', async () => {
  const pkg = await withOwnListBullet();
  assert.equal(await pkg.styles.idFor('ListBullet'), 'Aufzhlungszeichen');
  const lists = plain(await pkg.numberingDefinitionsPart.readContents());
  assert.deepEqual(await pkg.styles.ensure('ListBullet', { lists: { ListBullet: { numId: 77 } } }), ['ListBullet']);
  assert.deepEqual(plain(await pkg.numberingDefinitionsPart.readContents()), lists, 'no list is added, so the ids chosen for one aren\'t used');
  const body = await pkg.getBody();
  body.insertParagraph('own', 'End').styleId = 'Aufzhlungszeichen';
  body.insertParagraph('copy', 'End').styleId = 'ListBullet';
  assert.deepEqual((await labelled(await WordprocessingMLPackage.load(await pkg.save()))).slice(-2), ['\u2022\town', '\u2022\tcopy']);
  // the level is still nobody else's: a style of another name, or a custom one of the name, brings no label
  const styles = await stylesPart(pkg).getContents();
  const copy = styles.style.find((s) => s.styleId === 'ListBullet');
  copy.customStyle = true;
  pkg.refreshPropertyResolver();
  assert.equal((await labelled(pkg)).at(-1), 'copy');
  delete copy.customStyle;
  copy.name.val = 'Meine Liste';
  pkg.refreshPropertyResolver();
  assert.equal((await labelled(pkg)).at(-1), 'copy');
});

test('a copied list style is numbered as the original, as Word 365 has it (docx4j\'s round styleids-w3)', async () => {
  const lines = async (pkg) => (await Texts.of(pkg, { list_labels: true })).blocks.slice(-3).map((b) => [b.text, b.listLabel, b.indentLeft, b.indentHanging,
    b.numbering && [b.numbering.level, b.numbering.format, b.numbering.levelText, b.numbering.start, b.numbering.value]]);
  const source = await load('word/g2-list-copied.docx');
  const docx4js = await lines(source);
  const ids = ['Aufzhlungszeichen', 'ListBullet', 'Aufzhlungszeichen'];
  assert.deepEqual((await source.getBody()).paragraphs.slice(-3).map((p) => p.styleId), ids);
  assert.deepEqual(docx4js.map((line) => line[4]), [1, 2, 3].map((n) => [0, 'bullet', '\uF0B7', 1, n]), 'one list, the copy\'s paragraph counted in it');
  assert.deepEqual(docx4js, await lines(await load('word/g2-list-copied.word.docx')));

  // ours, by the same steps, and as Markdown (in a font that isn't a code one, as the document's Courier New is)
  const pkg = await withOwnListBullet();
  await pkg.styles.ensure('ListBullet');
  const body = await pkg.getBody();
  docx4js.forEach(([text], i) => { body.insertParagraph(text, 'End').styleId = ids[i]; });
  const entries = unzipSync(await pkg.save());
  assert.deepEqual(await lines(await WordprocessingMLPackage.load(zipSync(entries))), docx4js);
  entries['word/styles.xml'] = strToU8(strFromU8(entries['word/styles.xml']).replaceAll('Courier New', 'Arial'));
  const markdown = await MarkdownExporter.export(await WordprocessingMLPackage.load(zipSync(entries)));
  assert.deepEqual(markdown.match(/^- .*$/gm), ['- A bullet by the document\'s id.', '- A bullet by the English id.', '- Another by the document\'s id.']);
});

/** What a body's paragraphs read as: the text, the style's name, the list label, and the formatting. */
async function reading(pkg) {
  const body = await pkg.getBody();
  await pkg.getMainDocumentPart().getRunFontSelector();
  const styles = await stylesOf(pkg);
  const labels = new Map((await Texts.of(pkg, { list_labels: true })).blocks.map((b) => [b.text, b.listLabel]));
  return body.paragraphs.map((p) => ({
    text: p.text, label: labels.get(p.text),
    // Word leaves out the w:pStyle of the default style
    style: styles.find((s) => (p.p.pPr?.pStyle === undefined ? s.type === 'paragraph' && s._default : s.styleId === p.p.pPr.pStyle.val)).name.val.toLowerCase(),
    font: [p.font.name, p.font.size, p.font.bold, p.font.italic, p.font.color],
    // 0 where nothing states the line spacing, 12 where it is stated as single: Word's save leaves a table cell's out
    paragraph: [p.spaceBefore, p.spaceAfter, p.lineSpacing || 12, p.leftIndent, p.firstLineIndent],
  }));
}

test('this package\'s own output, opened and saved by Word 365: the document\'s text as it was, what was added as it reads here (round core-ts-own-styles)', async () => {
  for (const [before, unedited, edited, added] of [
    ['b0-german.docx', 'o1-b0-before', 'o2-b0-edited', 16],
    ['b0-german.docx', 'o1-b0-before', 'o3-b0-own-list', 3],
    ['german-word2019.docx', 'o4-word-before', 'o5-word-edited', 16],
  ]) {
    const was = await reading(await load(`own/${unedited}.word.docx`));
    const word = await load(`own/${edited}.word.docx`);
    const now = await reading(word);
    assert.deepEqual(was, await reading(await load(before)), `${before}: read as Word saved it`);
    assert.equal(now.length, was.length + added, edited);
    assert.deepEqual(now.slice(0, was.length), was, `${edited}: the text that was there`);
    assert.deepEqual(now, await reading(await load(`own/${edited}.docx`)), `${edited}: read here as in Word's save`);
    // Word made one style of each pair, and kept one default of each type
    const styles = await stylesOf(word);
    const names = styles.map((s) => `${s.type} ${s.name.val.toLowerCase()}`);
    assert.equal(new Set(names).size, names.length, `${edited}: a name given twice`);
    assert.deepEqual(styles.filter((s) => s._default).map((s) => s.type).sort(), ['character', 'numbering', 'paragraph', 'table'], edited);
  }
  const at = async (file, text) => (await reading(await load(`own/${file}.word.docx`))).find((p) => p.text === text);
  // Heading2, asked for by its English id, is the document's own heading 2, and the lists are numbered
  assert.deepEqual((await at('o2-b0-edited', 'Added: Heading2, by its English id.')).font, ['Courier New', 20, false, false, '#C00000']);
  for (const file of ['o2-b0-edited', 'o5-word-edited']) {
    assert.deepEqual([(await at(file, 'Added: ListNumber, one.')).label, (await at(file, 'Added: ListNumber, two.')).label], ['1.\t', '2.\t'], file);
    assert.ok((await at(file, 'Added: ListBullet, one.')).label, file);
  }
  const bullets = (await reading(await load('own/o3-b0-own-list.word.docx'))).slice(-3);
  assert.ok(bullets[0].label);
  assert.deepEqual(bullets.map((b) => ({ ...b, text: '' })), Array(3).fill({ ...bullets[0], text: '' }), 'the three alike, whichever id they name');
});

test('the ids of the lists that list styles bring can be chosen, and the rest step past them', async () => {
  const pkg = await load('b0-german.docx');
  await pkg.styles.ensure(['ListBullet', 'ListNumber', 'ListNumber2', '1ai'], {
    lists: { ListBullet: { numId: 1234567, abstractNumId: '7654321' }, ListNumber2: { numId: 1 }, '1ai': { abstractNumId: 0 }, ListBullet5: { numId: 5 } },
  });
  const numbering = await pkg.numberingDefinitionsPart.getContents();
  const ids = async (id) => {
    const numId = (await styleOf(pkg, id)).pPr.numPr.numId.val;
    return [numId, numbering.num.find((n) => n.numId === numId).abstractNumId.val];
  };
  assert.deepEqual(await ids('ListBullet'), [1234567, 7654321]);
  assert.deepEqual(await ids('ListNumber'), [2, 1], 'the next free ones that nobody chose');
  assert.deepEqual(await ids('ListNumber2'), [1, 2]);
  assert.deepEqual(await ids('1ai'), [3, 0]);
  assert.equal(numbering.num.length, 4, 'ListBullet5 wasn\'t asked for, so its ids aren\'t used');
  assert.equal(numbering.abstractNum.length, 4);
  (await pkg.getBody()).insertParagraph('a bullet', 'End').styleId = 'ListBullet';
  assert.equal((await labelled(await WordprocessingMLPackage.load(await pkg.save()))).at(-1), '\u2022\ta bullet');
});

test('ids that clash, or can\'t be a list\'s, are refused with nothing changed', async () => {
  const seed = await load('b0-german.docx');
  await seed.numbering.newList();
  const bytes = await seed.save();
  const pkg = await WordprocessingMLPackage.load(bytes);
  for (const [ids, lists, message] of [
    ['ListBullet', { ListBullet: { numId: 1 } }, /The numId 1 is already in use/],
    ['ListBullet', { ListBullet: { abstractNumId: 1 } }, /The abstractNumId 1 is already in use/],
    [['Quote', 'ListBullet', 'ListNumber'], { ListBullet: { numId: 9 }, ListNumber: { numId: '9' } }, /The numId 9 is chosen for two lists/],
    [['ListBullet', 'ListNumber'], { ListBullet: { abstractNumId: 9 }, ListNumber: { abstractNumId: 9 } }, /The abstractNumId 9 is chosen for two lists/],
    ['ListBullet', { ListBullet: { numId: 0 } }, /A numId must be an integer from 1, not 0/],
    ['Quote', { ListBullet: { abstractNumId: -1 } }, /An? abstractNumId must be an integer from 0, not -1/],
    ['ListBullet', { Quote: { numId: 9 } }, /The style Quote brings no list, .* ListBullet, /],
    ['Heading2', { NoSuchStyle: { numId: 9 } }, /The style NoSuchStyle brings no list/],
  ]) {
    await assert.rejects(pkg.styles.ensure(ids, { lists }), message);
    assert.equal(pkg.numberingDefinitionsPart.isUnmarshalled, false, String(message));
    assert.equal(stylesPart(pkg).isUnmarshalled, false, String(message));
  }
  assert.deepEqual(unzipSync(await pkg.save())['word/numbering.xml'], unzipSync(bytes)['word/numbering.xml']);

  const none = await load('b0-german.docx');
  await assert.rejects(none.styles.ensure(['ListBullet', 'ListNumber'], { lists: { ListBullet: { numId: 9 }, ListNumber: { numId: 9 } } }), /chosen for two lists/);
  assert.equal(none.numberingDefinitionsPart, undefined, 'and no numbering part is made for a call that is refused');
});
