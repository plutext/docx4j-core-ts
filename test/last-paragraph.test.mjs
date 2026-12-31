// CR-002 section 79: an inserted last paragraph rejected, as Word 365 rejects it. In the body and a text box it goes; a cell and
// a content control keep one empty paragraph; with text left it stays, bare. Held to Word's saves of the round
// core-ts-last-mark (test/last-paragraph/), and to docx4j's RejectedLastParagraphTest.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { PlainText, Texts, WordprocessingMLPackage } from '../dist/index.mjs';
import { documentShape } from './helpers.mjs';

const dir = join(dirname(fileURLToPath(import.meta.url)), 'last-paragraph');
const bytes = (name) => new Uint8Array(readFileSync(join(dir, name)));
const textOf = async (pkg, options) => PlainText.of(await Texts.of(pkg, options));

test("the files are the round's and Word's, unedited", () => {
  const sums = readFileSync(join(dir, 'SHA1SUMS'), 'utf8').trim().split('\n').map((l) => l.split(/\s+/));
  assert.deepEqual(sums.map(([, name]) => name).sort(), readdirSync(dir).filter((f) => f.endsWith('.docx')).sort());
  for (const [sum, name] of sums) assert.equal(createHash('sha1').update(bytes(name)).digest('hex'), sum, name);
});

test("Accept All and Reject All leave what Word's do on all 16 files, and each view is its resolved copy", async () => {
  let held = 0;
  for (const file of readdirSync(dir).filter((f) => f.endsWith('.docx') && !/\.(accepted|rejected)\.docx$/.test(f))) {
    for (const [view, saved, resolve] of [['accepted', 'accepted', 'acceptAllRevisions'], ['original', 'rejected', 'rejectAllRevisions']]) {
      const pkg = await WordprocessingMLPackage.load(bytes(file));
      await pkg[resolve]();
      assert.deepEqual(documentShape(await pkg.save()), documentShape(bytes(`${file.slice(0, -5)}.${saved}.docx`)), `${file}, ${view}`);
      assert.equal(await textOf(await WordprocessingMLPackage.load(bytes(file)), { view }), await textOf(pkg), `${file}, ${view} view`);
      held++;
    }
  }
  assert.equal(held, 32);
});

// ---------------------------------------------------------------- docx4j's RejectedLastParagraphTest

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
let id = 10;
const attributes = () => ` w:id="${id++}" w:author="A" w:date="2025-01-01T00:00:00Z"`;
const run = (s) => `<w:r><w:t>${s}</w:t></w:r>`;
const plain = (s) => `<w:p><w:pPr><w:ind w:left="720"/></w:pPr>${run(s)}</w:p>`;
/** A centred paragraph whose mark is inserted. */
const marked = (content) => `<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:ins${attributes()}/></w:rPr></w:pPr>${content}</w:p>`;
const whole = (s) => marked(`<w:ins${attributes()}>${run(s)}</w:ins>`);
const table = (more = '') => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>${run('cell')}</w:p>${more}</w:tc></w:tr></w:tbl>`;
const control = (content) => `<w:sdt><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const box = (content) => `<w:p><w:r><w:pict><v:shape id="b" type="#_x0000_t202" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`;

function load(body, parts = {}) {
  const names = Object.keys(parts);
  return WordprocessingMLPackage.load(zipSync(Object.fromEntries(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${OFFICE}document.main+xml"/>${names.map((n) => `<Override PartName="/word/${n}1.xml" ContentType="${OFFICE}${n}+xml"/>`).join('')}</Types>`,
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${names.map((n, i) => `<Relationship Id="rId${i + 1}" Type="${R}/${n}" Target="${n}1.xml"/>`).join('')}</Relationships>`,
    'word/document.xml': `<w:document ${NS}><w:body>${body}</w:body></w:document>`,
    ...Object.fromEntries(names.map((n) => [`word/${n}1.xml`, parts[n]])),
  }).map(([name, xml]) => [name, strToU8(xml)]))));
}

/** The document rejected, its original view having read as it does. */
async function rejected(body, parts) {
  const pkg = await load(body, parts);
  await pkg.rejectAllRevisions();
  assert.equal(await textOf(await load(body, parts), { view: 'original' }), await textOf(pkg), body);
  return pkg;
}
const shapeOf = async (body) => documentShape(await (await rejected(body)).save());

test('an inserted last paragraph goes, with one or two whole, or empty', async () => {
  for (const last of [whole('two'), marked(''), whole('two') + whole('three'), whole('two') + marked('')]) assert.deepEqual(await shapeOf(plain('one') + last), ['one/ind']);
});

test('after a table the table is last', async () => {
  assert.deepEqual(await shapeOf(table() + whole('two')), ['tbl:cell:cell']);
});

test('only the mark inserted: the text stays, with no paragraph properties', async () => {
  assert.deepEqual(await shapeOf(plain('one') + marked(run('two'))), ['one/ind', 'two']);
  assert.deepEqual(await shapeOf(plain('one') + marked(run('two')) + whole('three')), ['one/ind', 'two']);
});

test('the same in a text box', async () => {
  assert.deepEqual(await shapeOf(box(plain('one') + whole('two')) + plain('end')), ['', 'box:one/ind', 'end/ind']);
  assert.deepEqual(await shapeOf(box(plain('one') + marked(run('two'))) + plain('end')), ['', 'box:one/ind', 'box:two', 'end/ind']);
});

test('a cell and a control keep one empty paragraph', async () => {
  assert.deepEqual((await shapeOf(table(whole('two')) + plain('end'))).length, 3);
  assert.deepEqual((await shapeOf(control(plain('one') + whole('two')) + plain('end'))).length, 3);
});

test('a body inserted whole keeps a paragraph', async () => {
  assert.equal((await shapeOf(whole('one') + whole('two'))).length, 1);
  assert.equal((await shapeOf(table().replace('<w:tr>', `<w:tr><w:trPr><w:ins${attributes()}/></w:trPr>`) + whole('two'))).length, 1);
});

test('a bookmark that began before the paragraph keeps its end', async () => {
  const pkg = await rejected(`<w:p><w:bookmarkStart w:id="900" w:name="b"/>${run('one')}</w:p>${marked(`<w:ins${attributes()}>${run('two')}</w:ins><w:bookmarkEnd w:id="900"/>`)}`);
  const xml = strFromU8(unzipSync(await pkg.save())['word/document.xml']);
  assert.deepEqual([xml.split('<w:bookmarkStart ').length, xml.split('<w:bookmarkEnd ').length, xml.split(/<w:p[ >]/).length], [2, 2, 2]);
});

// ---------------------------------------------------------------- this package's own

test("a section's properties after the paragraph stay the body's", async () => {
  const pkg = await rejected(`${plain('one')}${whole('two')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`);
  const saved = await pkg.save();
  assert.deepEqual(documentShape(saved), ['one/ind']);
  assert.match(strFromU8(unzipSync(saved)['word/document.xml']), /<w:sectPr>/);
});

test('a header, by the text box rule, which Word was not asked about: the paragraph goes', async () => {
  const body = `${plain('one')}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>`;
  const pkg = await load(body, { header: `<w:hdr ${NS}>${plain('head')}${whole('new')}</w:hdr>` });
  await pkg.rejectAllRevisions();
  assert.equal(strFromU8(unzipSync(await pkg.save())['word/header1.xml']).split(/<w:p[ >]/).length, 2);
});

test('paragraphs this package adds at the end under tracking go when they are rejected, one by one from either end or all at once', async () => {
  for (const at of ['all', 0, -1]) {
    const pkg = await load(plain('one'));
    const body = await pkg.getBody();
    pkg.changeTrackingMode = 'TrackAll';
    body.insertParagraph('two', 'End');
    body.insertParagraph('three', 'End');
    pkg.changeTrackingMode = 'Off';
    if (at === 'all') await pkg.rejectAllRevisions();
    else for (let changes = body.getTrackedChanges(); changes.length > 0; changes = body.getTrackedChanges()) assert.ok(changes.at(at).reject());
    assert.deepEqual(documentShape(await pkg.save()), ['one/ind'], String(at));
  }
});

test('a mark and the text before it tracked by two authors, a content control next: the paragraph goes, accepted or rejected, as when one author has both', async () => {
  const by = (author, kind, content) => `<w:${kind} w:id="${id++}" w:author="${author}" w:date="2025-01-01T00:00:00Z">${content}</w:${kind}>`;
  for (const [kind, text, resolve, view] of [['del', '<w:r><w:delText>x</w:delText></w:r>', 'acceptAllRevisions', 'accepted'], ['ins', run('x'), 'rejectAllRevisions', 'original']]) {
    for (const [mark, content] of [['A', 'A'], ['B', 'A']]) {
      const body = `${plain('one')}<w:p><w:pPr><w:rPr>${by(mark, kind, '')}</w:rPr></w:pPr>${by(content, kind, text)}</w:p>${control(plain('in'))}${plain('end')}`;
      const pkg = await load(body);
      await pkg[resolve]();
      assert.deepEqual(documentShape(await pkg.save()), ['one/ind', 'sdt:in/ind', 'end/ind'], `${kind} ${mark} ${content}`);
      assert.equal(await textOf(await load(body), { view }), await textOf(pkg));
    }
  }
});

test('an inserted last paragraph holding only a bookmark whose deletion is rejected goes, in the view too', async () => {
  const body = `${table()}${marked(`<w:del${attributes()}><w:bookmarkStart w:id="900" w:name="b"/><w:bookmarkEnd w:id="900"/></w:del>`)}`;
  assert.deepEqual(await shapeOf(body), ['tbl:cell:cell']);
});
