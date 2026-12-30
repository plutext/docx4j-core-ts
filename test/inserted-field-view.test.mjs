// CR-012 section 36.11: what is tracked inside a field that was itself inserted, in the text model's views (WD REQ-406: a view
// is the text of the resolved document). docx4j's InsertedFieldViewTest mirrored, whose cases are docx4j-python's, and this
// package's own.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { strToU8, zipSync } from 'fflate';
import { PlainText, Texts, WordprocessingMLPackage } from '../dist/index.mjs';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" '
  + 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
  + 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';

let id = 10;
const tracked = (kind, content, author = 'A') => `<w:${kind} w:id="${id++}" w:author="${author}" w:date="2025-01-01T00:00:00Z">${content}</w:${kind}>`;
const ins = (content) => tracked('ins', content);
const del = (text) => tracked('del', `<w:r><w:delText xml:space="preserve">${text} </w:delText></w:r>`);
const run = (text) => `<w:r><w:t xml:space="preserve">${text} </w:t></w:r>`;
const ch = (type) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const box = (content) => '<w:r><w:pict><v:shape id="b" type="#_x0000_t202" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>'
  + `<w:p>${content}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const math = (content) => `<m:oMath><m:r><m:t>z</m:t></m:r>${content}</m:oMath>`;
const mr = (text) => `<m:r><m:t>${text}</m:t></m:r>`;
const OPEN = `${ch('begin')}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>`;
const END = ch('end');
/** Word's form of a field inserted under tracking: its instruction and its end each in a w:ins, its result plain between them. */
const field = (first, result, last) => ins(first) + ch('separate') + result + ins(last);

function load(body, comments) {
  const word = comments === undefined ? '' : `<Relationship Id="rId1" Type="${R}/comments" Target="comments.xml"/>`;
  return WordprocessingMLPackage.load(zipSync(Object.fromEntries(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${OFFICE}document.main+xml"/>${comments === undefined ? '' : `<Override PartName="/word/comments.xml" ContentType="${OFFICE}comments+xml"/>`}</Types>`,
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${word}</Relationships>`,
    'word/document.xml': `<w:document ${NS}><w:body><w:p>${run('a')}${body}${run('b')}</w:p><w:p>${run('last')}</w:p></w:body></w:document>`,
    ...(comments === undefined ? {} : { 'word/comments.xml': `<w:comments ${NS}>${comments}</w:comments>` }),
  }).map(([name, xml]) => [name, strToU8(xml)]))));
}

/** Each case: its body, the accepted view's text and the original's. The first ten are docx4j's. */
const CASES = {
  'a deletion in a text box': [field(OPEN, box(run('kept') + del('gone')), END), 'a b \nkept \nlast \n', 'a b \nlast \n'],
  'an insertion in a text box': [field(OPEN, box(run('kept') + ins(run('new'))), END), 'a b \nkept new \nlast \n', 'a b \nlast \n'],
  'a text box in the insertion': [field(box(run('kept') + del('gone')) + OPEN, run('r'), END), 'a r b \nkept \nlast \n', 'a b \nlast \n'],
  'an inserted field in a text box in one': [field(OPEN, box(field(OPEN, box(run('kept') + del('gone')), del('gone') + END)), END), undefined, 'a b \nlast \n'],
  'a deletion before the end': [field(OPEN, run('r'), run('x') + del('gone') + END), 'a r x b \nlast \n', 'a b \nlast \n'],
  'a deletion after the end': [field(OPEN, run('r'), END + run('x') + del('gone')), 'a r x b \nlast \n', 'a b \nlast \n'],
  'a deletion before the field': [field(run('x') + del('gone') + OPEN, run('r'), END), 'a x r b \nlast \n', 'a b \nlast \n'],
  'a move from it': [field(OPEN, run('r'), tracked('moveFrom', run('gone')) + END), 'a r b \nlast \n', 'a b \nlast \n'],
  "an equation's deletion": [field(OPEN, math(tracked('del', mr('gone'))), END), 'a $z$b \nlast \n', 'a $zgone$b \nlast \n'],
  "an equation's insertion": [field(OPEN, math(tracked('ins', mr('new'))), END), 'a $znew$b \nlast \n', 'a $z$b \nlast \n'],
  // a kept mc:AlternateContent in the result: Reject All takes the field's runs and leaves the element
  'an mc:AlternateContent among the runs': [field(OPEN, `<mc:AlternateContent><mc:Choice Requires="wps">${run('kept')}${del('gone')}${ins(run('new'))}</mc:Choice></mc:AlternateContent>`, END),
    'a kept new b \nlast \n', 'a kept gone b \nlast \n'],
  'two fields, the second begun in the first\'s last insertion': [ins(OPEN) + ch('separate') + run('r') + ins(del('gone') + END + OPEN) + ch('separate') + run('s') + ins(del('too') + END),
    'a r s b \nlast \n', undefined],
};

test("docx4j's InsertedFieldViewTest: each view is its resolved copy, in four readings", async () => {
  for (const [name, [body, accepted, original]] of Object.entries(CASES)) {
    for (const [view, shown, resolve] of [['accepted', accepted, 'acceptAllRevisions'], ['original', original, 'rejectAllRevisions']]) {
      if (shown !== undefined) assert.equal(PlainText.of(await Texts.of(await load(body), { view })), shown, `${name}, ${view}`);
      const copy = await load(body);
      await copy[resolve]();
      for (const options of [{}, { field_codes: true }, { hidden: true }, { fields: 'update' }]) {
        assert.equal(PlainText.of(await Texts.of(await load(body), { view, ...options })), PlainText.of(await Texts.of(copy, options)), `${name}, ${view}, ${JSON.stringify(options)}`);
      }
    }
  }
});

test('the field is one change to a caller, whatever is in it, and a reading changes nothing', async () => {
  for (const name of ['a deletion before the end', "an equation's deletion", 'a move from it']) {
    const pkg = await load(CASES[name][0]);
    const listed = async () => (await pkg.getAllTrackedChanges()).map((c) => c.kind);
    const before = await listed();
    assert.equal(before.length, 1, `${name}: ${before}`);
    await Texts.of(pkg, { view: 'accepted' });
    await Texts.of(pkg, { view: 'original' });
    assert.deepEqual(await listed(), before);
  }
});

test('a comment on nothing but text deleted inside such a field goes with it in the view, as Accept All takes it', async () => {
  const comment = `<w:comment w:id="7" w:author="A"><w:p>${run('on the deleted')}</w:p></w:comment>`;
  const body = field(OPEN, run('r'), `${tracked('del', `<w:commentRangeStart w:id="7"/><w:r><w:delText>gone</w:delText></w:r>`)}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>${END}`);
  const options = { comments: true };
  const view = await Texts.of(await load(body, comment), { view: 'accepted', ...options });
  const copy = await load(body, comment);
  await copy.acceptAllRevisions();
  assert.equal(PlainText.of(view), PlainText.of(await Texts.of(copy, options)));
  assert.equal(PlainText.of(view), 'a r b \nlast \n');
  assert.match(PlainText.of(await Texts.of(await load(body, comment), { view: 'markup', ...options })), /on the deleted/);
});

test('the markup view marks what is tracked in an equation in a text box in such a field', async () => {
  // docx4j's shows no mark there: its original view drops the whole field, and no longer lists what is in its text boxes
  const pkg = await load(field(OPEN, box(math(tracked('ins', mr('new')))), END));
  assert.match(PlainText.of(await Texts.of(pkg, { view: 'markup' })), /\{--\$z\$--\}\{\+\+\$znew\$\+\+\}/);
});

test('thousands of inserted fields are read in time', async () => {
  const many = (inner) => load(Array.from({ length: 1500 }, () => field(OPEN, run('r'), run('x') + inner + END)).join(''));
  for (const inner of ['', del('gone')]) {
    const pkg = await many(inner);
    const start = performance.now();
    assert.equal(PlainText.of(await Texts.of(pkg)).split(' x ').length, 1501);
    assert.ok(performance.now() - start < 8000, `${(performance.now() - start).toFixed(0)} ms`);
  }
});
