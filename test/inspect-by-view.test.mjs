// CR-036 section 5.7 (WD 0.114's REQ-905, docx4j 15ce88760): whether a finding is in an output is judged by the formatting
// that output's view reads (REQ-408), as the text model writes it. Text hidden with tracking on is in the original view, so
// it is unseen there, not omitted; so too a note reached from such text, text joined to another paragraph, and
// text.formatting_join's marks. docx4j's OriginalFormattingTest's inspector cases mirrored; the rest is this package's own.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage, Inspect, Texts, TextOptions } from '../dist/index.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const VIEWS = ['accepted', 'original', 'markup'];
const C = ' w:id="1" w:author="A" w:date="2026-12-29T00:00:00Z"';
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
/** A run with this formatting now, and what a tracked change of it recorded where `was` is given. */
const r = (text, now = '', was = undefined, content = `<w:t xml:space="preserve">${text}</w:t>`) =>
  `<w:r><w:rPr>${now}${was === undefined ? '' : `<w:rPrChange${C}><w:rPr>${was}</w:rPr></w:rPrChange>`}</w:rPr>${content}</w:r>`;
const p = (runs, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`;
const deleted = `<w:rPr><w:del${C}/></w:rPr>`;
const secret = '<w:pStyle w:val="Secret"/>';

/** docx4j's labels-and-struck document with this body, a hidden paragraph style, a table style hiding its first row, and a note. */
async function built(body, { note, styles = true } = {}) {
  const e = unzipSync(await readFile(join(here, 'labels-and-struck', 'text-labels-and-struck.docx')));
  const edit = (name, f) => { e[name] = strToU8(f(strFromU8(e[name]))); };
  edit('word/document.xml', (x) => x.replace(/<w:body>.*<\/w:body>/s, () => `<w:body>${body}<w:sectPr/></w:body>`));
  if (styles) {
    edit('word/styles.xml', (x) => x.replace('</w:styles>', '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Secret"><w:name w:val="Secret"/><w:rPr><w:vanish/></w:rPr></w:style>'
      + '<w:style w:type="table" w:customStyle="1" w:styleId="HidT"><w:name w:val="HidT"/><w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style></w:styles>'));
  } else {
    delete e['word/styles.xml'];
    edit('word/_rels/document.xml.rels', (x) => x.replace(/<Relationship [^>]*styles\.xml"[^>]*\/>/, ''));
    edit('[Content_Types].xml', (x) => x.replace(/<Override [^>]*styles\.xml"[^>]*\/>/, ''));
  }
  if (note !== undefined) {
    e['word/footnotes.xml'] = strToU8(`<w:footnotes ${NS}><w:footnote w:id="2">${note}</w:footnote></w:footnotes>`);
    edit('word/_rels/document.xml.rels', (x) => x.replace('</Relationships>', '<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>'));
    edit('[Content_Types].xml', (x) => x.replace('</Types>', '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'));
  }
  return WordprocessingMLPackage.load(zipSync(e));
}

const finding = async (pkg, kind, excerpt) => (await Inspect.of(pkg)).findings.find((f) => f.kind === kind && f.excerpt === excerpt);
/** Its group in the accepted, the original and the markup view. */
const groups = (f, format = 'plain') => VIEWS.map((view) => f.group(TextOptions.of({ view }), format)).join(' ');
/** What the finding says of each view is what the text model writes in it. */
async function agrees(pkg, f, text = f.excerpt) {
  for (const view of VIEWS) {
    const o = TextOptions.of({ view });
    assert.equal(f.isIn(o, 'plain'), (await Texts.plainText(pkg, o)).includes(text), `${text}, ${view}`);
  }
}

test('hiddenIsJudgedByTheView: text hidden with tracking on is unseen in the original view, omitted in the others', async () => {
  const pkg = await built(p(r('now', '<w:vanish/>', '') + r('before', '', '<w:vanish/>') + r('always', '<w:vanish/>') + r('tiny', '<w:sz w:val="2"/>', '<w:sz w:val="2"/><w:vanish/>')));
  const now = await finding(pkg, 'text.hidden', 'now');
  assert.equal(groups(now), 'omitted unseen omitted');
  assert.deepEqual([...now.reveal.options], ['hidden: true']);
  assert.equal(now.isIn(TextOptions.of({ hidden: true }), 'plain'), true);
  assert.equal(groups(await finding(pkg, 'text.hidden', 'always')), 'omitted omitted omitted');
  assert.equal(await finding(pkg, 'text.hidden', 'before'), undefined, 'no longer hidden');
  // another finding in text the original view leaves out
  const tiny = await finding(pkg, 'text.tiny', 'tiny');
  assert.equal(groups(tiny), 'unseen omitted unseen');
  assert.deepEqual([...tiny.reveal.options], []);
  await agrees(pkg, now);
  await agrees(pkg, tiny);
  assert.equal(now.address, 'body/0');
  assert.equal(tiny.address, 'body/0');
});

test('the counts follow: one finding moves from omitted to unseen under the original view', async () => {
  const i = await Inspect.of(await built(p(r('now', '<w:vanish/>', '') + r('shown'))));
  const counts = (view) => { const c = i.counts(TextOptions.of({ view }), 'plain'); return [c.unseen, c.omitted]; };
  const [unseen, omitted] = counts('accepted');
  assert.deepEqual(counts('markup'), [unseen, omitted]);
  assert.deepEqual(counts('original'), [unseen + 1, omitted - 1]);
});

test('a paragraph hidden whole with tracking on, its mark too, and one hidden by a style change', async () => {
  const mark = `<w:rPr><w:vanish/><w:rPrChange${C}><w:rPr/></w:rPrChange></w:rPr>`;
  const pkg = await built(p(r('whole', '<w:vanish/>', ''), mark) + p(r('styled'), `${secret}<w:pPrChange${C}><w:pPr/></w:pPrChange>`) + p(r('end')));
  for (const text of ['whole', 'styled']) {
    const f = await finding(pkg, 'paragraph.hidden', text);
    assert.equal(groups(f), 'omitted unseen omitted', text);
    assert.equal(f.address, text === 'whole' ? 'body/0' : 'body/1', 'read with hidden: true, as its reveal says');
    await agrees(pkg, f);
  }
});

test('joinedTextIsJudgedByTheStyleItJoins: hidden by its own style, in the accepted view with the next paragraph\'s', async () => {
  const pkg = await built(p(r('one'), secret + deleted) + p(r('two')));
  const f = (await Inspect.of(pkg)).findings.find((x) => x.excerpt === 'one');
  assert.equal(groups(f), 'unseen omitted omitted');
  await agrees(pkg, f);
  // two marks deleted: the style is the last paragraph's
  const chain = await built(p(r('one'), deleted) + p(r('two'), deleted) + p(r('three'), secret));
  const all = await Inspect.of(await built(p(r('one', '<w:sz w:val="2"/>'), deleted) + p(r('two'), deleted) + p(r('three'), secret)));
  assert.equal(groups(all.findings.find((x) => x.kind === 'text.tiny')), 'omitted unseen unseen');
  assert.equal((await Texts.plainText(chain, TextOptions.of({}))).includes('one'), false);
});

test('aJoinIsJudgedByTheViewsMarks: struck in part with tracking on, the original view has no mark to show the parts apart', async () => {
  const joined = async (now, was) => finding(await built(p(r('1.316', now, was) + r('1.335'))), 'text.formatting_join', '1.3161.335');
  for (const format of ['plain', 'markdown', 'blocks']) assert.equal(groups(await joined('<w:strike/>', ''), format), 'info unseen info', format);
  // raised, not struck: plain text never shows it, Markdown and the blocks in the views that have it
  const raised = await joined('<w:vertAlign w:val="superscript"/>', '');
  assert.equal(groups(raised), 'unseen unseen unseen');
  assert.equal(groups(raised, 'markdown'), 'info unseen info');
  // struck by both, a different way before: plain text's ~~ in each view that is struck
  assert.equal(groups(await joined('<w:strike/>', '<w:vertAlign w:val="superscript"/>')), 'info unseen info');
  assert.equal(groups(await joined('<w:strike/>', '<w:vertAlign w:val="superscript"/>'), 'markdown'), 'info info info');
  const f = await joined('<w:strike/>');
  assert.equal(groups(f), 'info info info');
  assert.equal(f.group(TextOptions.of({ struck: 'asis' }), 'plain'), 'unseen');
});

test('aNoteOfAHiddenReference: a note whose reference was hidden with tracking on is reached in the original view', async () => {
  const ref = r('', '<w:vanish/>', '', '<w:footnoteReference w:id="2"/>');
  const pkg = await built(p(r('body') + ref), { note: p(r('note', '<w:sz w:val="2"/>')) });
  const f = await finding(pkg, 'text.tiny', 'note');
  assert.equal(groups(f), 'omitted unseen omitted');
  await agrees(pkg, f);
});

test('a note with two references is read through the one the default options reach', async () => {
  const ref = (now, was) => r('', now, was, '<w:footnoteReference w:id="2"/>');
  const pkg = await built(p(r('body') + ref('<w:vanish/>', '') + ref('', '<w:vanish/>')), { note: p(r('note', '<w:sz w:val="2"/>')) });
  const f = await finding(pkg, 'text.tiny', 'note');
  assert.deepEqual([...f.reveal.options], []);
  assert.equal(f.isIn(TextOptions.of({}), 'plain'), true);
  assert.ok((await Texts.plainText(pkg, TextOptions.of({}))).includes('note'));
});

test('in a note, whose part has views of its own', async () => {
  const ref = r('', '', undefined, '<w:footnoteReference w:id="2"/>');
  const pkg = await built(p(r('body') + ref), { note: p(r('joins'), secret + deleted) + p(r('now', '<w:vanish/>', '') + r('last')) });
  const now = await finding(pkg, 'text.hidden', 'now');
  assert.equal(groups(now), 'omitted unseen omitted');
  const joins = (await Inspect.of(pkg)).findings.find((x) => x.excerpt === 'joins');
  assert.equal(groups(joins), 'unseen omitted omitted');
  await agrees(pkg, now);
  await agrees(pkg, joins);
});

test('in a table cell, the table style\'s conditional formatting beneath what the change recorded', async () => {
  const table = (runs) => `<w:tbl><w:tblPr><w:tblStyle w:val="HidT"/><w:tblLook w:val="0020" w:firstRow="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${p(runs)}</w:tc></w:tr></w:tbl>`;
  const pkg = await built(table(r('shown', '<w:vanish w:val="0"/><w:sz w:val="2"/>', '<w:sz w:val="2"/>') + r('cell', '', '<w:vanish w:val="0"/>')) + p(r('end')));
  const tiny = await finding(pkg, 'text.tiny', 'shown');
  assert.equal(groups(tiny), 'unseen omitted unseen');
  const hidden = await finding(pkg, 'text.hidden', 'cell');
  assert.equal(groups(hidden), 'omitted unseen omitted');
  await agrees(pkg, tiny);
  await agrees(pkg, hidden);
});

test('in a package with no styles part, where docx4j reads the formatting as it is now', async () => {
  const pkg = await built(p(r('now', '<w:vanish/>', '') + r('tiny', '<w:sz w:val="2"/>', '<w:vanish/>')), { styles: false });
  assert.equal(pkg.getMainDocumentPart().styleDefinitionsPart, undefined);
  const now = await finding(pkg, 'text.hidden', 'now');
  assert.equal(groups(now), 'omitted unseen omitted');
  await agrees(pkg, now);
  await agrees(pkg, await finding(pkg, 'text.tiny', 'tiny'));
});

test('a hidden paragraph is in no view that its revisions take its text out of', async () => {
  const mark = '<w:rPr><w:vanish/></w:rPr>';
  const ins = (x) => `<w:ins${C}>${x}</w:ins>`;
  const del = (text) => `<w:del${C}>${r('', '<w:vanish/>', '', `<w:delText xml:space="preserve">${text}</w:delText>`)}</w:del>`;
  const now = (text) => r(text, '<w:vanish/>', '');
  const both = `<w:ins${C}>${del('both')}</w:ins>`;
  const pkg = await built(p(ins(now('new')), mark) + p(del('old'), mark) + p(both, mark) + p(ins(now('added')) + r('kept', '<w:vanish/>'), mark)
    + p(ins(now('more')) + now('stays'), mark) + p(r('end')));
  for (const [text, expected] of [['new', 'omitted omitted omitted'], ['old', 'omitted unseen omitted'], ['both', 'omitted omitted omitted'],
    ['addedkept', 'omitted omitted omitted'], ['morestays', 'omitted unseen omitted']]) {
    const f = await finding(pkg, 'paragraph.hidden', text);
    assert.equal(groups(f), expected, text);
    await agrees(pkg, f, text === 'morestays' ? 'stays' : text);
  }
});

test('known corner, as docx4j\'s: a join into a table\'s first cell', async () => {
  // the text goes to the front of the cell, which the table style hides; the finding is judged by the paragraph's own
  const cell = `<w:tbl><w:tblPr><w:tblStyle w:val="HidT"/><w:tblLook w:val="0020" w:firstRow="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${p(r('cell'))}</w:tc></w:tr></w:tbl>`;
  const table = await built(p(r('tiny', '<w:sz w:val="2"/>'), deleted) + cell + p(r('end')));
  assert.equal((await finding(table, 'text.tiny', 'tiny')).isIn(TextOptions.of({}), 'plain'), true);
  assert.equal((await Texts.plainText(table, TextOptions.of({}))).includes('tiny'), false);
});

test('an inspection reading the views changes nothing', async () => {
  const pkg = await built(p(r('now', '<w:vanish/>', '')) + p(r('one'), secret + deleted) + p(r('two')));
  const before = await Texts.plainText(pkg, TextOptions.of({ view: 'markup', hidden: true }));
  await Inspect.of(pkg);
  assert.equal(pkg.getMainDocumentPart().isUnmarshalled, false);
  assert.equal(await Texts.plainText(pkg, TextOptions.of({ view: 'markup', hidden: true })), before);
});
