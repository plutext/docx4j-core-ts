// CR-012 section 35 (WD 0.113's REQ-510, docx4j b07c6ff2e): in the text model's markup view a numbered paragraph whose mark is
// tracked as deleted or moved away has its number in the original, and any other its number once the changes are accepted.
// Held to Word's printed pages (docx4j's round delcount-w1: test/deleted-list-labels/printed/, pdftotext -layout of Word's PDF
// of each document, All Markup inline), which print a live paragraph's old number too, struck, before its new one where the two
// differ; and to on-screen.docx, whose items say the number to expect, looked at in Word by Jason Harrop on 29 December 2026.
// docx4j's TrackedNumberTest mirrored. listLabels() follows Office JS instead: deleted-list-labels.test.mjs.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, MarkdownExporter, Emulator, NumberingState } from '../dist/index.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const file = (name) => readFile(join(here, 'deleted-list-labels', name));
const load = async (name) => WordprocessingMLPackage.load(await file(name));
const flat = (blocks) => blocks.flatMap((b) => [b, ...b.rows.flatMap((r) => r.cells.flatMap((c) => flat(c.blocks)))]);

/** Each numbered paragraph's label in a view, by its text. */
async function labels(pkg, view) {
  const { blocks } = await Texts.of(pkg, { view });
  return new Map(flat(blocks).filter((b) => b.listLabel !== undefined).map((b) => [b.text, b.listLabel.trim()]));
}

/**
 * The old numbers Word strikes that aren't this package's original view's (it writes none of them): list S's follow the restart
 * below, and N5's has no moved-in N4 before it, whose move is on its mark alone and so stays after Reject All here.
 */
const WORDS_OLD = { 'N5 live': '4.', 'S2 live': '1.', 'S4 live': '3.' };

test('Word\'s printed pages: 83 of the 86 numbers, both counts, and the three that are Word\'s own departure', async () => {
  let checked = 0;
  const departs = {};
  for (const name of ['dc1-one-level', 'dc2-levels-moves', 'dc3-start-override', 'dc4-headings']) {
    const pkg = await load(`${name}.docx`);
    const [markup, original, accepted] = [await labels(pkg, 'markup'), await labels(pkg, 'original'), await labels(pkg, 'accepted')];
    const printed = [...(await file(`printed/${name}.txt`)).toString('utf8').matchAll(/^\s*(\S+)\s+([A-Z]\d+ \w+)$/gm)].filter(([, label]) => /^[(\d]/.test(label));
    assert.equal(printed.length, markup.size, name);
    for (const [, page, text] of printed) {
      checked++;
      const shown = markup.get(text);
      const gone = / (?:deleted|movesource|markdeleted)$/.test(text);
      // held to the page alone: list N, whose move is on its marks with no moved text or range, which Accept All leaves; and
      // P2, whose text is deleted and its mark kept, so that the accepted view has no text to find it by
      if (gone) assert.equal(shown, original.get(text), text);
      else if (!/^(?:N\d|P2) /.test(text)) assert.equal(shown, [...accepted].find(([t]) => t.endsWith(text))?.[1], text);   // P5's text follows P4's there
      // a live paragraph's old number stands before its new one where they differ
      const before = WORDS_OLD[text] ?? original.get(text);
      const old = gone || before === undefined || before === shown ? '' : before;
      if (page !== old + shown) departs[text] = [page, shown];
    }
  }
  assert.equal(checked, 86);
  // a w:startOverride applied again after a deleted item no live one came before: an accident of Word's, not followed (docx4j the same)
  assert.deepEqual(departs, { 'Q2 deleted': ['1.', '2.'], 'Q3 deleted': ['1.', '3.'], 'S3 deleted': ['2.', '3.'] });
});

test('Word\'s screen: every item of on-screen.docx has the number its text says, a list starting at 5 and a sub-item under 2 among them', async () => {
  const { blocks } = await Texts.of(await load('on-screen.docx'), { view: 'markup' });
  const items = blocks.filter((b) => b.listLabel !== undefined);
  assert.equal(items.length, 18);
  for (const b of items) {
    const expected = /(?:struck out, then|expect) ([\d.]+)(?: \(once only\))?$/.exec(b.text)[1];
    assert.equal(b.listLabel.trim(), `${expected}.`, b.text);
  }
});

test('the markup view\'s Markdown has the same numbers, a new list where the count steps back', async () => {
  const pkg = await load('on-screen.docx');
  const markdown = await new MarkdownExporter().export(await Texts.of(pkg, { view: 'markup' }), pkg);
  assert.ok(markdown.startsWith('**List A: automatic numbers**\n\n1. live: expect 1\n2. live: expect 2\n3. {--deleted: expect 3--}\n4. {--deleted: expect 4--}\n'
    + '5. {--deleted: expect 5--}\n\n3) live: expect 6 struck out, then 3\n'), markdown);
  assert.ok(markdown.includes('\n1. live: expect 1\n2. {++inserted: expect 2++}\n\n2) {--deleted: expect 2--}\n3) live: expect 3 (once only)\n'), markdown);
});

const CHANGE = ' w:id="1" w:author="A" w:date="2026-12-29T00:00:00Z"';
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const numPr = (numId = 1) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`;
const p = (text, marks = [], pPr = numPr(), after = '') => `<w:p><w:pPr>${pPr}${marks.length ? `<w:rPr>${marks.map((m) => `<w:${m}${CHANGE}/>`).join('')}</w:rPr>` : ''}${after}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const was = (pPr) => `<w:pPrChange${CHANGE}><w:pPr>${pPr}</w:pPr></w:pPrChange>`;

/** docx4j's labels-and-struck document with this body, list 1 `1.` and list 2 a bullet. */
async function built(body) {
  const entries = unzipSync(await readFile(join(here, 'labels-and-struck', 'text-labels-and-struck.docx')));
  entries['word/document.xml'] = strToU8(strFromU8(entries['word/document.xml']).replace(/<w:body>.*<\/w:body>/s, `<w:body>${body}</w:body>`));
  const list = (id, fmt, text) => `<w:abstractNum w:abstractNumId="${id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:suff w:val="space"/><w:lvlText w:val="${text}"/></w:lvl></w:abstractNum>`;
  entries['word/numbering.xml'] = strToU8(`<w:numbering ${NS}>${list(1, 'decimal', '%1.')}${list(2, 'bullet', '\u2013')}`
    + '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num></w:numbering>');
  return WordprocessingMLPackage.load(zipSync(entries));
}
const text = async (body, view = 'markup') => PlainText.of(await Texts.of(await built(body), { view }));

test('TrackedNumberTest.insertedAndDeleted, and an inserted one; with no tracked change the plain count', async () => {
  assert.equal(await text(p('x') + p('x', ['del']) + p('x', ['del']) + p('x')), '1. x\n2. x\n3. x\n2. x\n');
  assert.equal(await text(p('x') + p('x') + p('x')), '1. x\n2. x\n3. x\n');
  assert.equal(await text(p('a') + p('b', ['ins']) + p('c', ['del']) + p('d')), '1. a\n2. b\n2. c\n3. d\n');
  // moved in counts as inserted, moved away as deleted
  assert.equal(await text(p('a') + p('b', ['moveTo']) + p('c', ['moveFrom']) + p('d')), '1. a\n2. b\n2. c\n3. d\n');
  // inserted, then deleted: in neither document, so it moves neither count (unmeasured in Word)
  assert.equal(await text(p('a') + p('b', ['ins', 'del']) + p('c', ['del']) + p('d')), '1. a\n2. b\n2. c\n2. d\n');
});

test('TrackedNumberTest.aNumberTakenAway: a paragraph taken out of the list still counts in the original', async () => {
  assert.equal(await text(p('a') + p('b', [], '', was(numPr())) + p('c', ['del']) + p('d')), '1. a\nb\n3. c\n2. d\n');
});

test('a deleted paragraph with no number in the original has none, but for a bullet it was given since', async () => {
  assert.equal(await text(p('a') + p('b', ['del'], numPr(), was('')) + p('c', ['del']) + p('d')), '1. a\nb\n2. c\n2. d\n');
  assert.equal(await text(p('a') + p('b', ['del'], numPr(2), was('')) + p('c')), '1. a\n\u2013 b\n2. c\n');
});

test('TrackedNumberTest.inATableCellAndANote: one count through a table', async () => {
  const tc = (x) => `<w:tr><w:tc>${x}</w:tc></w:tr>`;
  const out = await text(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${tc(p('one') + p('gone', ['del']))}${tc(p('two'))}</w:tbl>`);
  for (const line of ['1. one', '2. gone', '2. two']) assert.ok(out.includes(line), out);
});

test('the accepted and original views are as they were: one count each', async () => {
  const body = p('a') + p('b', ['ins']) + p('c', ['del']) + p('d');
  assert.equal(await text(body, 'accepted'), '1. a\n2. b\n3. cd\n');
  assert.equal(await text(body, 'original'), '1. a\n2. bc\n3. d\n');
});

test('Emulator.getShownNumber: the state holds the original\'s count beside its own; a copy has both, a reset neither', async () => {
  const pkg = await built(p('a') + p('b', ['del']) + p('c'));
  const [a, b, c] = (await pkg.getBody()).paragraphs.map((x) => x.p.pPr);
  await pkg.getNumberingEmulator();
  const state = new NumberingState();
  const next = (pPr, s = state) => Emulator.getShownNumber(pkg, pPr, s).numString;
  assert.deepEqual([next(a), next(b)], ['1.', '2.']);
  const copy = state.copy();
  assert.deepEqual([next(c), next(b)], ['2.', '4.']);
  assert.deepEqual([next(c, copy), next(b, copy)], ['2.', '4.'], 'the copy counts on from where it was made, on its own');
  state.reset();
  assert.equal(state.isEmpty, true);
  assert.deepEqual([next(b), next(c)], ['1.', '1.']);
});
