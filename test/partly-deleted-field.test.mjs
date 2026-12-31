// CR-002 section 79: a field with its begin or its end tracked as deleted goes whole when the deletion is accepted, with what
// is in it, and what stands either side of it is one paragraph (WD REQ-409). Held to Word 365's saves after Accept All and
// Reject All (test/partly-deleted-fields/: the rounds core-ts-field-spans, cr043-mp1, cr043-mf1 and wd116), and to docx4j's
// PartlyDeletedFieldTest.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { PlainText, Texts, WordprocessingMLPackage } from '../dist/index.mjs';
import { Word } from '../dist/office-js/index.mjs';
import { documentShape } from './helpers.mjs';

const dir = join(dirname(fileURLToPath(import.meta.url)), 'partly-deleted-fields');
const bytes = (name) => new Uint8Array(readFileSync(join(dir, name)));
const textOf = async (pkg, options) => PlainText.of(await Texts.of(pkg, options));
const VERBS = [['accepted', 'acceptAllRevisions'], ['original', 'rejectAllRevisions']];
const SAVED = { accepted: 'accepted', original: 'rejected' };

test("the files are the rounds' and Word's, unedited", () => {
  const sums = readFileSync(join(dir, 'SHA1SUMS'), 'utf8').trim().split('\n').map((l) => l.split(/\s+/));
  const files = readdirSync(dir, { withFileTypes: true }).filter((d) => d.isDirectory()).flatMap((d) => readdirSync(join(dir, d.name)).map((f) => `${d.name}/${f}`));
  assert.deepEqual(sums.map(([, name]) => name).sort(), files.sort());
  for (const [sum, name] of sums) assert.equal(createHash('sha1').update(bytes(name)).digest('hex'), sum, name);
});

/**
 * A field whose begin and end are in different places (two cells, a cell and what follows its table, a control and what follows
 * it): left as it was, the deleted mark alone taken. What Word makes of each is in its save; here is ours, accepted.
 */
const DIFFERENT_PLACES = {
  'b2-cell-to-cell-begin': ['tbl:cell:to <QUOTE "k">|r1/ParaOne/ind', 'tbl:cell:r2} and/ParaTwo/center', 'next/ParaThree/right', 'END'],
  'b2-cell-to-cell-end': ['tbl:cell:to {<QUOTE "k">|r1/ParaOne/ind', 'tbl:cell:r2 and/ParaTwo/center', 'next/ParaThree/right', 'END'],
  'b3-cell-to-after-begin': ['tbl:cell:to <QUOTE "k">|r1/ParaOne/ind', 'r2} and/ParaTwo/center', 'END'],
  'b3-cell-to-after-end': ['tbl:cell:to {<QUOTE "k">|r1/ParaOne/ind', 'r2 and/ParaTwo/center', 'END'],
  'b4-before-to-cell-begin': ['to <QUOTE "k">|r1/ParaOne/ind', 'tbl:cell:r2} and/ParaTwo/center', 'next/ParaThree/right', 'END'],
  'b4-before-to-cell-end': ['to {<QUOTE "k">|r1/ParaOne/ind', 'tbl:cell:r2 and/ParaTwo/center', 'next/ParaThree/right', 'END'],
  'b6-control-to-after-begin': ['sdt:to <QUOTE "k">|r1/ParaOne/ind', 'r2} and/ParaTwo/center', 'next/ParaThree/right', 'END'],
  'b6-control-to-after-end': ['sdt:to {<QUOTE "k">|r1/ParaOne/ind', 'r2 and/ParaTwo/center', 'next/ParaThree/right', 'END'],
};

test("Accept All and Reject All leave what Word's do, paragraph for paragraph, and each view is its resolved copy", async () => {
  let held = 0;
  const left = new Set(Object.keys(DIFFERENT_PLACES));
  for (const round of ['core-ts-field-spans', 'cr043-mp1', 'cr043-mf1', 'wd116']) {
    for (const file of readdirSync(join(dir, round)).filter((f) => !/\.(accepted|rejected)\.docx$/.test(f))) {
      const name = file.slice(0, -5);
      for (const [view, resolve] of VERBS) {
        const input = bytes(`${round}/${file}`);
        const pkg = await WordprocessingMLPackage.load(input);
        await pkg[resolve]();
        const [ours, word] = [documentShape(await pkg.save()), documentShape(bytes(`${round}/${name}.${SAVED[view]}.docx`))];
        if (view === 'accepted' && DIFFERENT_PLACES[name]) {
          assert.deepEqual(ours, [name, ...DIFFERENT_PLACES[name]], name);
          assert.notDeepEqual(ours, word, `${name}: as Word's now, so the known difference has closed`);
          left.delete(name);
          continue;
        }
        assert.deepEqual(ours, word, `${round} ${name}, ${view}`);
        assert.equal(await textOf(await WordprocessingMLPackage.load(input), { view }), await textOf(pkg), `${round} ${name}, ${view} view`);
        held++;
      }
    }
  }
  assert.equal(held, 78);
  assert.deepEqual([...left], []);
});

test("Office JS's acceptAll and rejectAll through the Word shim, one change after another, give Word's too", async () => {
  for (const name of ['a1-two-begin', 'a3-mark-too', 'a6-nothing-either', 'a7-section-break', 'a8-end-alone', 'b1-table-inside-end', 'b7-control-inside', 'b8-in-one-cell', 'b9-in-one-control', 'b12-contents-end', 'b13-contents-end-paragraph']) {
    for (const [verb, saved] of [['acceptAll', 'accepted'], ['rejectAll', 'rejected']]) {
      const pkg = await WordprocessingMLPackage.load(bytes(`core-ts-field-spans/${name}.docx`));
      await Word.run(pkg, async (context) => {
        const changes = context.document.body.getTrackedChanges();
        changes[verb]();
        await context.sync();
      });
      assert.deepEqual(documentShape(await pkg.save()), documentShape(bytes(`core-ts-field-spans/${name}.${saved}.docx`)), `${name}, ${verb}`);
    }
  }
});

// ---------------------------------------------------------------- docx4j's PartlyDeletedFieldTest

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" '
  + 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
let id = 10;
const tracked = (kind, author, ...runs) => `<w:${kind} w:id="${id++}" w:author="${author}" w:date="2025-01-02T03:04:00Z">${runs.join('')}</w:${kind}>`;
const del = (...runs) => tracked('del', 'A', ...runs);
const ch = (type) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (s) => `<w:r><w:instrText xml:space="preserve">${s}</w:instrText></w:r>`;
const dcode = (s) => code(s).replaceAll('instrText', 'delInstrText');
const t = (s) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const dt = (s) => `<w:r><w:delText xml:space="preserve">${s}</w:delText></w:r>`;
const [B, S, E] = ['begin', 'separate', 'end'].map(ch);
const CODE_LEFT = () => del(B, dcode(' REF tab1 ')) + code('\\* MERGEFORMAT ') + del(S, dt('Table 1'), E);
const END_DELETED = () => B + code(' REF tab1 ') + S + t('Table 1') + del(E);
const BEGIN_DELETED = () => del(B) + code(' REF tab1 ') + S + t('Table 1') + E;
const CODE_PART_DELETED = () => B + code(' REF tab1 ') + del(dcode('\\* MERGEFORMAT ')) + S + t('Table 1') + E;

function loadBody(body) {
  return WordprocessingMLPackage.load(zipSync(Object.fromEntries(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/document.xml': `<w:document ${NS}><w:body>${body}</w:body></w:document>`,
  }).map(([name, xml]) => [name, strToU8(xml)]))));
}
const inLine = (field) => `<w:p>${t('to ')}${field}${t('and')}</w:p><w:p>${t('last')}</w:p>`;
const load = (field) => loadBody(inLine(field));
const view = async (body, name) => textOf(await loadBody(body), { view: name });
const xmlOf = async (pkg) => strFromU8(unzipSync(await pkg.save())['word/document.xml']);
const count = (xml, tag) => xml.split(new RegExp(`<${tag}[ >/]`)).length - 1;

async function stays(field, resolve, name) {
  const pkg = await load(field);
  await pkg[resolve]();
  const xml = await xmlOf(pkg);
  assert.equal(count(xml, 'w:fldChar'), 3, xml);
  assert.ok(xml.includes(' REF tab1 ') && !xml.includes('delInstrText') && !xml.includes('<w:del'), xml);
  assert.equal(await textOf(pkg), 'to Table 1and\nlast\n');
  assert.equal(await view(inLine(field), name), 'to Table 1and\nlast\n');
}

test('a field whose begin or end is deleted goes whole; in the markup view its result is deleted', async () => {
  for (const field of [CODE_LEFT(), END_DELETED(), BEGIN_DELETED()]) {
    const pkg = await load(field);
    await pkg.acceptAllRevisions();
    assert.doesNotMatch(await xmlOf(pkg), /instrText|fldChar|Table 1|<w:del/);
    assert.equal(await textOf(pkg), 'to and\nlast\n');
    assert.equal(await view(inLine(field), 'accepted'), 'to and\nlast\n');
    assert.equal(await view(inLine(field), 'markup'), 'to {--Table 1--}and\nlast\n');
    await stays(field, 'rejectAllRevisions', 'original');
  }
});

test('a field with part of its code deleted stays', async () => {
  await stays(CODE_PART_DELETED(), 'acceptAllRevisions', 'accepted');
  await stays(CODE_PART_DELETED(), 'rejectAllRevisions', 'original');
});

test("what else is in a run with the field's begin stays; a link in the field goes with all it holds", async () => {
  const field = `<w:r><w:t xml:space="preserve">x </w:t><w:fldChar w:fldCharType="begin"/><w:instrText> REF a </w:instrText></w:r>${S}<w:hyperlink w:anchor="a">${t('Table 1')}</w:hyperlink>${del(E, dt(' y'))}`;
  const pkg = await load(field);
  await pkg.acceptAllRevisions();
  assert.doesNotMatch(await xmlOf(pkg), /<w:hyperlink|instrText|fldChar/);
  assert.equal(await textOf(pkg), 'to x and\nlast\n');
  assert.equal(await view(inLine(field), 'accepted'), 'to x and\nlast\n');
});

test("one deletion accepted on its own, or one author's, takes the field too", async () => {
  const pkg = await load(END_DELETED());
  for (const change of await pkg.getAllTrackedChanges()) change.accept();
  assert.equal(await textOf(pkg), 'to and\nlast\n');
  const other = await load(tracked('ins', 'B', t('new ')) + BEGIN_DELETED());
  assert.equal(await other.acceptAllRevisions({ authors: ['A'] }), 1);
  const xml = await xmlOf(other);
  assert.ok(xml.includes('<w:ins ') && !xml.includes('instrText') && !xml.includes('Table 1'), xml);
});

const CENTRE = '<w:pPr><w:jc w:val="center"/></w:pPr>';
const RIGHT = '<w:pPr><w:jc w:val="right"/></w:pPr>';
const NEXT = `</w:p><w:p>${RIGHT}`;
const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>${t('cell')}</w:p></w:tc></w:tr></w:tbl>`;
const markDeleted = () => `<w:pPr><w:rPr>${del().replace('></w:del>', '/>')}</w:rPr></w:pPr>`;

/** Accepted: one paragraph, right-aligned, with nothing of the field; each view reads as its resolved copy. */
async function goesOver(content) {
  const body = `<w:p>${CENTRE}${t('to ')}${content}${t('and')}</w:p><w:p>${t('last')}</w:p>`;
  assert.equal(await view(body, 'accepted'), 'to and\nlast\n', body);
  const pkg = await loadBody(body);
  await pkg.acceptAllRevisions();
  let xml = await xmlOf(pkg);
  assert.doesNotMatch(xml, /instrText|fldChar|<w:del|<w:tbl>|<w:sdt>|"center"/);
  assert.ok(xml.includes('"right"'), xml);
  assert.equal(await textOf(pkg), 'to and\nlast\n');
  const rejected = await loadBody(body);
  await rejected.rejectAllRevisions();
  xml = await xmlOf(rejected);
  assert.ok(xml.includes('"right"') && xml.includes('"center"') && !xml.includes('<w:del'), xml);
  assert.equal(count(xml, 'w:fldChar'), 3);
  assert.equal(await textOf(rejected), await view(body, 'original'));
}

test('a field over several paragraphs goes whole, and what is either side of it is one paragraph', async () => {
  const name = ' MERGEFIELD Name ';
  await goesOver(del(B) + code(name) + S + t('one') + NEXT + t('two') + E);
  await goesOver(B + code(name) + S + t('one') + NEXT + t('two') + del(E));
  await goesOver(`${del(B, dcode(name), S)}${t('one')}</w:p><w:p>${t('middle')}${NEXT}${t('two')}${del(E)}`);
  await goesOver(del(B, dcode(name)) + code('\\* MERGEFORMAT ') + del(S, dt('one')) + NEXT + del(dt('two'), E));   // a real document's
});

test('a section break, a table or a control inside such a field goes with it', async () => {
  const open = B + code(' QUOTE "k" ') + S + t('one');
  const last = `<w:p>${RIGHT}${t('two')}${del(E)}`;
  await goesOver(`${open}</w:p>${TABLE}${last}`);
  await goesOver(`${open}</w:p><w:sdt><w:sdtContent><w:p>${t('held')}</w:p></w:sdtContent></w:sdt>${last}`);
  await goesOver(`${open}</w:p><w:p><w:pPr><w:sectPr/></w:pPr>${t('section')}</w:p>${last}`);
  // a deleted mark before the table is not judged by the table, which goes
  await goesOver(`${open}</w:p><w:p>${markDeleted()}${del(dt('gone'))}</w:p>${TABLE}${last}`);
  await goesOver(`${open}</w:p><w:p>${markDeleted()}${t('text')}</w:p>${TABLE}${last}`);
});

test("a contents table with its last end deleted loses its entries and keeps its heading and one empty paragraph", async () => {
  const entry = t('first') + B + code(' PAGEREF spot ') + S + t('1') + E;
  const body = `<w:sdt><w:sdtContent><w:p>${t('Contents')}</w:p><w:p>${B}${code(' TOC \\o ')}${S}${entry}</w:p><w:p>${entry}</w:p><w:p>${del(E)}</w:p></w:sdtContent></w:sdt><w:p>${t('last')}</w:p>`;
  const pkg = await loadBody(body);
  await pkg.acceptAllRevisions();
  const xml = await xmlOf(pkg);
  assert.doesNotMatch(xml, /first|fldChar|instrText/);
  assert.equal(count(xml, 'w:p'), 3);
  assert.equal(await view(body, 'accepted'), await textOf(pkg));
});

test('the paragraph mark inside deleted as well: joined once, by Accept All or one change at a time from either end', async () => {
  const body = `<w:p>${markDeleted()}${t('to ')}${del(B, dcode(' REF a '), S, dt('one'))}</w:p><w:p>${t('two')}${del(E)}${t('and')}</w:p><w:p>${t('last')}</w:p>`;
  assert.equal(await view(body, 'accepted'), 'to and\nlast\n');
  const all = await loadBody(body);
  await all.acceptAllRevisions();
  assert.equal(await textOf(all), 'to and\nlast\n');
  for (const at of [0, -1]) {
    const pkg = await loadBody(body);
    const story = await pkg.getBody();
    for (let changes = story.getTrackedChanges(); changes.length > 0; changes = story.getTrackedChanges()) assert.ok(changes.at(at).accept());
    assert.equal(await textOf(pkg), 'to and\nlast\n');
  }
});

// ---------------------------------------------------------------- this package's own

test('every mark and all the code and text deleted, the paragraph marks between not: joined, as docx4j; not measured in Word', async () => {
  await goesOver(del(B, dcode(' REF a '), S, dt('one')) + NEXT + del(dt('two'), E));
});

test('two fields sharing a deletion, one inside another, and one either side of a field that stays', async () => {
  const cases = {
    [`${B}${code(' A ')}${S}${t('one')}${del(E, B)}${code(' B ')}${S}${t('two')}${E}`]: 'to and\nlast\n',
    [`${B}${code(' A ')}${S}${B}${code(' B ')}${S}${t('in')}${del(E)}${t('out')}${E}`]: 'to outand\nlast\n',
    [`${B}${code(' A ')}${S}${B}${code(' B ')}${S}${t('in')}${E}${t('out')}${del(E)}`]: 'to and\nlast\n',
    [`${del(B)}${code(' A ')}${S}${t('one ')}${E}${B}${code(' B ')}${S}${t('kept ')}${E}${B}${code(' C ')}${S}${t('three')}${del(E)}`]: 'to kept and\nlast\n',
  };
  for (const [field, expected] of Object.entries(cases)) {
    assert.equal(await view(inLine(field), 'accepted'), expected, field);
    const pkg = await load(field);
    await pkg.acceptAllRevisions();
    assert.equal(await textOf(pkg), expected, field);
    const rejected = await load(field);
    await rejected.rejectAllRevisions();
    assert.equal(await view(inLine(field), 'original'), await textOf(rejected), field);
  }
});

test('a bookmark in the field goes with it, as one round deleted text does (section 45); one that reaches out of it stays, both ends', async () => {
  const [start, end] = ['<w:bookmarkStart w:id="900" w:name="b"/>', '<w:bookmarkEnd w:id="900"/>'];
  const open = B + code(' REF a ') + S;
  for (const [body, left] of [[inLine(open + start + t('Table 1') + end + del(E)), 0], [inLine(open + start + t('Table 1') + del(E) + t('x ') + end), 1]]) {
    const pkg = await loadBody(body);
    await pkg.acceptAllRevisions();
    const xml = await xmlOf(pkg);
    assert.deepEqual([count(xml, 'w:bookmarkStart'), count(xml, 'w:bookmarkEnd')], [left, left], body);
  }
});
