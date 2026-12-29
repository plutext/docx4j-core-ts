// CR-012 section 33 (WD 0.111 and 0.112; docx4j 0a0b8e703, its CR-046 section 12): list labels in the text by default
// (REQ-510), text struck by hand between ~~ (REQ-712, REQ-703, REQ-710), and each view reading the formatting its resolved
// document has (REQ-408). docx4j's ListLabelsAndStruckTest (over its own document, test/labels-and-struck/) and
// OriginalFormattingTest mirrored, and this package's own cases. The views against their resolved copies over every
// fixture is the agreement test's (text-extraction.test.mjs).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, TextOptions, MarkdownExporter, ResolvedView } from '../dist/index.mjs';
import { plain } from './helpers.mjs';

const dir = join(dirname(fileURLToPath(import.meta.url)), 'labels-and-struck');
const DOCX = await readFile(join(dir, 'text-labels-and-struck.docx'));
const load = (bytes = DOCX) => WordprocessingMLPackage.load(bytes);
const text = async (pkg, options = {}) => PlainText.of(await Texts.of(pkg, options));
const markdown = async (pkg, options = {}) => new MarkdownExporter().export(await Texts.of(pkg, options), pkg);

/** docx4j's document with another body, and styles and numbering added: Struck is its paragraph style, its lists 1 to 8. */
function built(body, { styles = '', nums = '' } = {}) {
  const entries = unzipSync(DOCX);
  const edit = (name, f) => { entries[name] = strToU8(f(strFromU8(entries[name]))); };
  edit('word/document.xml', (x) => x.replace(/<w:body>.*<\/w:body>/s, `<w:body>${body}</w:body>`));
  edit('word/styles.xml', (x) => x.replace('</w:styles>', `${styles}</w:styles>`));
  // w:abstractNum before w:num, as the schema has them
  const [abstract, num] = Array.isArray(nums) ? nums : ['', ''];
  edit('word/numbering.xml', (x) => x.replace('<w:num w:numId="1">', `${abstract}<w:num w:numId="1">`).replace('</w:numbering>', `${num}</w:numbering>`));
  return load(zipSync(entries));
}
const style = (id, rPr, pPr = '') => `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Standard"/><w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`;
const CHANGE = ' w:id="1" w:author="A" w:date="2026-12-29T00:00:00Z"';
const r = (rPr, t) => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (runs, pPr = '') => `<w:p>${pPr === '' ? '' : `<w:pPr>${pPr}</w:pPr>`}${runs}</w:p>`;
const rChange = (was) => `<w:rPrChange${CHANGE}><w:rPr>${was}</w:rPr></w:rPrChange>`;
const pChange = (was) => `<w:pPrChange${CHANGE}><w:pPr>${was}</w:pPr></w:pPrChange>`;
const numbered = (numId, ilvl = 0) => `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
const S = '<w:strike/>';
const SUB = '<w:vertAlign w:val="subscript"/>';
const SUP = '<w:vertAlign w:val="superscript"/>';

test('the document is docx4j\'s', async () => {
  const { files } = JSON.parse(await readFile(join(dir, 'manifest.json'), 'utf8'));
  assert.equal(createHash('sha1').update(DOCX).digest('hex'), files[0].sha1);
});

// ---------------------------------------------------------------- docx4j's ListLabelsAndStruckTest

const LABELS = '\u2022\tSymbol item\n'                                // U+F0B7 in Symbol
  + '\u2013\tArial item\n'                                            // a dash is ordinary text
  + '\u2610\tMS Gothic item\n'                                        // so is a box
  + '\u2022\tCourier New item\n'                                      // Word's second-level o
  + 'o\tArial item\n'                                                 // an o in any other font
  + '\u2022\tWingdings item\n'                                        // n in Wingdings
  + 'Arial item\n'                                                    // a level with no text
  + '1.2 Payment\n';                                                  // its w:suff is a space

test('ListLabelsAndStruckTest.byDefault: labels at the start of a line, struck text between ~~', async () => {
  assert.equal(await text(await load()), LABELS
    + '~~1.316~~1.335\n'
    + 'a ~~one two~~  b\n'                                            // one pair, whatever else differs, white space outside
    + '~~up~~\n~~down~~\n'                                            // a pair a line
    + '~~styled,~~ not this ~~but this~~\n'                           // by the paragraph's style
    + '~~by hand~~ ~~new~~\n'
    + '   \n'
    + '~~483~~\n');
});

test('ListLabelsAndStruckTest.inMarkup: the marks inside a revision\'s, the label outside', async () => {
  assert.ok((await text(await load(), { view: 'markup' })).includes('\n~~by hand~~ {--~~both~~tracked--}{++~~new~~++}\n'));
  const pkg = await built(p(`<w:del${CHANGE}><w:r><w:delText>gone</w:delText></w:r></w:del>`, numbered(8)));
  assert.equal(await text(pkg, { view: 'markup' }), '1.2 {--gone--}\n');
});

test('ListLabelsAndStruckTest.bothOff: the text as until 0.9.0', async () => {
  const old = await text(await load(), { list_labels: false, struck: 'asis' });
  assert.ok(old.startsWith('Symbol item\nArial item\n'), old);
  assert.ok(old.includes('\nPayment\n1.3161.335\na one two  b\nup\ndown\nstyled, not this but this\nby hand new\n'), old);
  assert.ok(!old.includes('~~'));
});

test('ListLabelsAndStruckTest.byName: the option, its default and the word-text profile\'s value; an unknown one refused', () => {
  assert.equal(TextOptions.of({ struck: 'asis' }).toMap().struck, 'asis');
  assert.equal(new TextOptions().toMap().struck, 'mark');
  assert.equal(new TextOptions().toMap().list_labels, true);
  assert.equal(new TextOptions().profile('word-text').struck, 'asis', 'Word\'s own text has no mark');
  assert.equal(TextOptions.of({ struck: 'asis' }).copy().struck, 'asis');
  assert.throws(() => TextOptions.of({ struck: 'criticmarkup' }), (e) => e.statement === 'REQ-712' && e.option === 'struck');
});

test('ListLabelsAndStruckTest.notInTheBlockModel: neither is in a block\'s text, which is what a reader finds and compares by', async () => {
  const result = await Texts.of(await load());
  assert.equal(result.blocks[0].text, 'Symbol item');
  assert.equal(result.blocks[0].listLabel, '\u2022\t');
  const figures = result.blocks.find((b) => b.text.startsWith('1.316'));
  assert.equal(figures.text, '1.3161.335');
  assert.deepEqual(figures.runs.map((run) => run.struck), [true, false]);
  // struck by its paragraph's style: the run adds nothing to it, so `strike` is false and `struck` true
  const styled = result.blocks.find((b) => b.text.startsWith('styled'));
  assert.deepEqual(styled.runs.map((run) => [run.strike, run.struck]), [[false, true], [false, false], [false, true]]);
});

test('its Markdown is docx4j\'s, byte for byte (docx4j 0a0b8e703, run on this document)', async () => {
  assert.equal(await markdown(await load()), '- Symbol item\n\n* Arial item\n\n- MS Gothic item\n\n* Courier New item\n\n- Arial item\n\n'
    + '* Wingdings item\n\n- Arial item\n\n# 1.2 Payment\n\n~~1.316~~1.335\n\na ~~one **two**~~  b\n\n~~up~~  \n~~down~~\n\n'
    + '~~styled,~~ not this ~~but this~~\n\n~~by hand~~ ~~new~~\n\n&#32;  \n\n~~48<sup>3</sup>~~\n');
  assert.ok((await markdown(await load(), { list_labels: false })).includes('\n# Payment\n'), 'a numbered heading without its number');
});

// ---------------------------------------------------------------- the rules, one by one

test('REQ-510: which bullets are font bullets, by the instance\'s level with its override', async () => {
  const level = (rest) => `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>${rest}</w:lvl>`;
  const fonts = (f) => `<w:rPr><w:rFonts ${f}/></w:rPr>`;
  const CASES = [
    ['a private-use character, whatever its font', `<w:lvlText w:val="\uF0A7"/>${fonts('w:ascii="Arial"')}`, '\u2022\t'],
    ['a private-use character among others', '<w:lvlText w:val="-\uE000"/>', '\u2022\t'],
    ['w:hAnsi where there is no w:ascii, in any case, trimmed', `<w:lvlText w:val="v"/>${fonts('w:hAnsi=" WINGDINGS 3 "')}`, '\u2022\t'],
    ['w:ascii before w:hAnsi', `<w:lvlText w:val="v"/>${fonts('w:ascii="Arial" w:hAnsi="Wingdings"')}`, 'v\t'],
    ['a picture, its text empty', '<w:suff w:val="nothing"/><w:lvlText w:val=""/><w:lvlPicBulletId w:val="0"/>', '\u2022'],
    ['O in Courier New isn\'t o', `<w:lvlText w:val="O"/>${fonts('w:ascii="Courier New"')}`, 'O\t'],
    ['a level with no text: no label, no suffix', '<w:suff w:val="space"/><w:lvlText w:val=""/>', undefined],
  ];
  const abstract = CASES.map(([, rest], i) => `<w:abstractNum w:abstractNumId="${20 + i}">${level(rest)}</w:abstractNum>`).join('');
  const num = CASES.map((_, i) => `<w:num w:numId="${20 + i}"><w:abstractNumId w:val="${20 + i}"/></w:num>`).join('')
    // the instance's own level: Wingdings' v with a space after it, over Arial's v with a tab
    + `<w:num w:numId="40"><w:abstractNumId w:val="23"/><w:lvlOverride w:ilvl="0">${level(`<w:suff w:val="space"/><w:lvlText w:val="v"/>${fonts('w:ascii="Wingdings"')}`)}</w:lvlOverride></w:num>`;
  const pkg = await built(CASES.map(([name], i) => p(r('', name), numbered(20 + i))).join('') + p(r('', 'overridden'), numbered(40)), { nums: [abstract, num] });
  const labels = (await Texts.of(pkg)).blocks.map((b) => [b.text, b.listLabel]);
  assert.deepEqual(labels, [...CASES.map(([name, , label]) => [name, label]), ['overridden', '\u2022 ']]);
});

test('REQ-510: a number\'s label is never a font bullet, whatever its font', async () => {
  const pkg = await built(p(r('', 'x'), numbered(20)), { nums: ['<w:abstractNum w:abstractNumId="20"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
    + '<w:lvlText w:val="%1."/><w:rPr><w:rFonts w:ascii="Wingdings"/></w:rPr></w:lvl></w:abstractNum>', '<w:num w:numId="20"><w:abstractNumId w:val="20"/></w:num>'] });
  assert.equal(await text(pkg), '1.\tx\n');
});

// Each row's Markdown is what docx4j 0a0b8e703 writes: its classes were run on 60 documents of random runs of these shapes,
// 2,400 paragraphs, and this package's text and Markdown were the same in each of the four readings (CR-012 section 33.5)
test('REQ-712, REQ-703, REQ-710: the pairs of ~~, in plain text and in Markdown', async () => {
  const HARD = '<w:r><w:rPr><w:strike/></w:rPr><w:t>up</w:t><w:br/><w:t>down</w:t></w:r>';
  const CASES = [
    // runs, plain text, Markdown
    [r(S, 'one') + r(`${S}<w:b/>`, 'two') + r('<w:dstrike/><w:i/>', 'three'), '~~onetwothree~~', '~~one**two**_three_~~'],
    [r('', 'a') + r(S, ' one ') + r(`<w:b/>${S}`, 'two'), 'a ~~one two~~', 'a ~~one **two**~~'],
    [r('', 'a') + r(S, '  ') + r('', 'b'), 'a  b', 'a  b'],
    [r(S, 'a') + r(S, '\u00A0') + r('', 'b'), '~~a~~\u00A0b', '~~a~~\u00A0b'],
    [HARD, '~~up~~\n~~down~~', '~~up~~  \n~~down~~'],
    [r(S, 'a') + r('<w:strike w:val="0"/>', 'b') + r(S, 'c'), '~~a~~b~~c~~', '~~a~~b~~c~~'],
    [r('', 'C') + r(S + SUB, 'x'), 'C~~x~~', 'C<sub>~~x~~</sub>'],                              // all of it lowered: the tag outside
    [r(S, 'C') + r(S + SUB, 'x'), '~~Cx~~', '~~C<sub>x</sub>~~'],                                // part of it: one pair round the tag
    [r(S + SUB, 'x') + r(S + SUP, 'y'), '~~xy~~', '~~<sub>x</sub><sup>y</sup>~~'],
    [r(`<w:rFonts w:ascii="Courier New"/>${S}`, 'f()') + r(S, ' b'), '~~f() b~~', '~~`f()` b~~'],
    [r(`<w:rFonts w:ascii="Courier New"/>${S}${SUP}`, 'f()'), '~~f()~~', '<sup>~~`f()`~~</sup>'],
    // a code span that is all white space has no marks, and ends the pair it stands in (found here, docx4j the same since)
    [r('', 'a') + r(`<w:rFonts w:ascii="Courier New"/>${S}`, '  ') + r('', 'b') + r(`<w:rFonts w:ascii="Courier New"/>${S}`, 'c'), 'a  b~~c~~', 'a`  `b~~`c`~~'],
    [r(S, 'a') + '<w:r><w:rPr><w:strike/></w:rPr><w:tab/></w:r>' + r(S, 'b'), '~~a\tb~~', '~~a\tb~~'],
    [r(`${S}<w:caps/>`, 'shout'), '~~SHOUT~~', '~~SHOUT~~'],
    [r('', 'own ~~marks~~'), 'own ~~marks~~', 'own \\~\\~marks\\~\\~'],                          // the document's own stand in plain text
  ];
  const pkg = await built(CASES.map(([runs]) => p(runs)).join(''));
  assert.deepEqual((await text(pkg)).slice(0, -1).split(/\n(?!~~down)/), CASES.map(([, t]) => t));
  assert.deepEqual((await markdown(pkg)).slice(0, -1).split('\n\n'), CASES.map(([, , md]) => md));
});

test('REQ-712: an equation and what the package adds are never inside a pair; a run that writes nothing parts nothing', async () => {
  const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
  const pkg = await built(p(r(S, 'a') + `<m:oMath ${M}><m:r><w:rPr>${S}</w:rPr><m:t>x</m:t></m:r></m:oMath>` + r(S, 'b'))
    + p(r(S, 'a') + '<w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" Type="Embed" ProgID="Package"/></w:object></w:r>' + r(S, 'b')));
  const result = await Texts.of(pkg);
  assert.equal(PlainText.of(result), '~~a~~$x$~~b~~\n~~ab~~\n');
  assert.deepEqual(result.blocks[1].runs.map((run) => run.kind), ['TEXT', 'OBJECT', 'TEXT'], 'the object is there, with no text');
});

test('struck text with a long run of spaces in it is read in linear time', async () => {
  const pkg = await built(p(r(S, `a${' '.repeat(300_000)}b`)));
  const started = performance.now();
  assert.equal((await text(pkg)).length, 300_000 + 2 + 4 + 1);
  assert.ok((await markdown(pkg)).startsWith('~~a '));
  assert.ok(performance.now() - started < 10_000);
});

// ---------------------------------------------------------------- docx4j's OriginalFormattingTest (REQ-408)

const ORIGINAL = [
  [S, ''], ['', S], ['<w:caps/>', ''], ['', '<w:caps/>'], ['<w:vanish/>', ''], ['', '<w:vanish/>'],
].map(([now, was], i) => r(now + rChange(was), 'abcdef'[i]) + r('', ';')).join('');
const HIDDEN = '<w:vanish/>';
const original = () => built(p(ORIGINAL)
  // a paragraph hidden, its mark too, with tracking on
  + p(r(HIDDEN + rChange(''), 'g'), `<w:rPr>${HIDDEN}${rChange('')}</w:rPr>`)
  + p(r('', 'end')));

/** Every PARENT pointer of a tree, by object: what a reading must leave as it was. */
function parents(root) {
  const out = new Map();
  const walk = (o) => {
    if (typeof o !== 'object' || o === null || out.has(o)) return;
    out.set(o, o.PARENT);
    for (const [k, v] of Object.entries(o)) if (k !== 'PARENT') walk(v);
  };
  walk(root);
  return out;
}

test('OriginalFormattingTest.eachViewReadsItsOwnFormatting, and a reading changes nothing', async () => {
  const ORIGINAL_TEXT = 'a;~~b~~;c;D;e;;\ng\nend\n';
  const ACCEPTED_TEXT = '~~a~~;b;C;d;;f;\nend\n';
  const pkg = await original();
  const main = pkg.getMainDocumentPart();
  await main.getContents();
  const before = plain(main.contents);
  const pointers = parents(main.contents);
  assert.equal(await text(pkg, { view: 'original' }), ORIGINAL_TEXT);
  assert.equal(await text(pkg), ACCEPTED_TEXT);
  assert.deepEqual(plain(main.contents), before);
  const after = parents(main.contents);
  assert.equal(after.size, pointers.size);
  let moved = 0;
  for (const [o, parent] of pointers) if (after.get(o) !== parent) moved++;
  assert.equal(moved, 0, 'every PARENT pointer as it was');

  await pkg.rejectAllRevisions();
  assert.equal(PlainText.of(await Texts.ofResolved(pkg, { view: 'original' })), ORIGINAL_TEXT);
  const accepted = await original();
  await accepted.acceptAllRevisions();
  assert.equal(PlainText.of(await Texts.ofResolved(accepted)), ACCEPTED_TEXT);
});

test('OriginalFormattingTest.joinedTextIsInTheStyleItJoins: its own style\'s strike, hiding and capitals gone, in both views', async () => {
  const styles = style('Hid', HIDDEN) + style('Caps', '<w:caps/>');
  const DEL = `<w:rPr><w:del${CHANGE}/></w:rPr>`;
  const INS = `<w:rPr><w:ins${CHANGE}/></w:rPr>`;
  const body = (mark) => [['Struck', ''], ['Hid', ''], ['', 'Hid'], ['Caps', ''], ['', 'Caps']].map(([from, to]) => {
    const pStyle = (id) => (id === '' ? '' : `<w:pStyle w:val="${id}"/>`);
    return p(r('', 'one'), pStyle(from) + mark) + p(r('', 'two'), pStyle(to));
  }).join('');
  const joined = 'onetwo\nonetwo\nonetwo\nONETWO\n';                  // the pair joined into the hiding style has no line
  const accepted = await built(body(DEL), { styles });
  assert.equal(await text(accepted), joined);
  assert.equal(await text(await built(body(INS), { styles }), { view: 'original' }), joined);
  assert.equal(await text(accepted, { view: 'original' }), '~~one~~\ntwo\ntwo\none\nONE\ntwo\none\nTWO\n', 'the marks are there in the other view');
});

// ---------------------------------------------------------------- the rest of REQ-408 and REQ-510's original view

/** What a view says of each paragraph, and the same of the document resolved. */
async function bothWays(make, view, options = {}) {
  const read = (result) => result.blocks.map((b) => [b.text, b.style, b.listLabel, b.indentLeft, b.indentHanging, b.numbering?.value,
    b.runs.map((run) => [run.text, run.bold, run.italic, run.monospace, run.struck, run.strike, run.caps, run.verticalAlignment])]);
  const copy = await make();
  if (view === 'original') await copy.rejectAllRevisions(); else await copy.acceptAllRevisions();
  return [read(await Texts.of(await make(), { view, ...options })), read(await Texts.ofResolved(copy, { view, ...options }))];
}

test('REQ-510, REQ-408: in the original view a paragraph has the style, list, count and indent its w:pPrChange recorded', async () => {
  const make = () => built([
    p(r('', 'first'), numbered(8)),
    p(r('', 'numbering added'), numbered(8) + pChange('')),
    p(r('', 'numbering removed'), pChange(numbered(8))),
    p(r('', 'styled'), `<w:pStyle w:val="berschrift1"/>${pChange(`<w:pStyle w:val="Struck"/>${numbered(8)}`)}`),
    p(r('', 'indented'), `${numbered(8)}<w:ind w:left="1440"/>${pChange(`${numbered(8)}<w:ind w:left="700"/>`)}`),
    p(r('', 'last'), numbered(8)),
  ].join(''));
  assert.equal(await text(await make(), { view: 'original' }), '1.2 first\nnumbering added\n2.2 numbering removed\n3.2 ~~styled~~\n4.2 indented\n5.2 last\n');
  assert.equal(await text(await make()), '1.2 first\n2.2 numbering added\nnumbering removed\nstyled\n3.2 indented\n4.2 last\n');
  const [view, resolved] = await bothWays(make, 'original');
  assert.deepEqual(view, resolved);
  assert.deepEqual(view[4].slice(3, 5), [700, undefined]);
});

test('REQ-408: every formatting property a w:rPrChange records, a character style\'s too, and in a table cell', async () => {
  const PROPERTIES = [S, '<w:dstrike/>', '<w:b/>', '<w:i/>', '<w:caps/>', SUP, SUB, HIDDEN, '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>', '<w:rStyle w:val="Code"/>'];
  const styles = '<w:style w:type="character" w:customStyle="1" w:styleId="Code"><w:name w:val="Code"/><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:strike/></w:rPr></w:style>'
    + '<w:style w:type="table" w:customStyle="1" w:styleId="Grid"><w:name w:val="Grid"/><w:rPr><w:strike/></w:rPr></w:style>' + style('Hid', HIDDEN);
  const paragraphs = PROPERTIES.flatMap((x) => [p(r(x + rChange(''), 'added')), p(r(rChange(x), 'removed'))]).join('');
  const table = `<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${paragraphs}`
    + `${p(r('', 'moved into hiding'), `<w:pStyle w:val="Hid"/>${pChange('')}`)}</w:tc></w:tr></w:tbl>`;
  const flat = async (pkg, how) => (await Texts[how](pkg, { view: 'original' })).blocks[0].rows[0].cells[0].blocks.map((b) => [b.text, b.runs.map((x) => ({ ...x }))]);
  for (const view of ['original', 'accepted']) {
    const [seen, resolved] = await bothWays(() => built(paragraphs, { styles }), view);
    assert.deepEqual(seen, resolved, view);
  }
  const make = () => built(table + p(''), { styles });
  const copy = await make();
  await copy.rejectAllRevisions();
  const strip = (cells) => cells.map(([t, runs]) => [t, runs.map(({ officeOffset, ...rest }) => rest)]);
  const seen = strip(await flat(await make(), 'of'));
  assert.deepEqual(seen, strip(await flat(copy, 'ofResolved')));
  assert.equal(seen.at(-1)[0], 'moved into hiding');
});

test('REQ-408: a paragraph mark hidden by a tracked change is there in the original view: a line, its text hidden or not', async () => {
  const hiddenMark = `<w:rPr>${HIDDEN}${rChange('')}</w:rPr>`;
  const make = () => built(p(r(HIDDEN, 'x'), hiddenMark) + p(r(HIDDEN, 'x'), `<w:rPr>${rChange(HIDDEN)}</w:rPr>`) + p(r('', 'end')));
  for (const view of ['original', 'accepted']) {
    assert.equal(await text(await make(), { view }), '\nend\n', view);
    const pkg = await make();
    const { body } = await pkg.getMainDocumentPart().getContents();
    const found = (await Texts.of(pkg, { view })).blocks[0].source;
    assert.equal(found, body.content[view === 'original' ? 0 : 1].value, `${view}: the paragraph whose mark is shown there`);
  }
});

test('REQ-408: the properties the original view reads are the ones Reject All leaves, the recorded ones untouched', async () => {
  const body = p(r('', 'a'), `<w:pStyle w:val="Struck"/><w:rPr><w:b/>${rChange('<w:i/>')}</w:rPr>${pChange('<w:numPr><w:numId w:val="20"/></w:numPr><w:ind w:left="720" w:hanging="360"/>')}`)
    + p(r('', 'b'), `<w:rPr><w:ins${CHANGE}/>${HIDDEN}${rChange('')}</w:rPr>`) + p(r('', 'c'), `<w:jc w:val="center"/>${pChange('')}`);
  const nums = ['<w:abstractNum w:abstractNumId="20"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'
    + '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>', '<w:num w:numId="20"><w:abstractNumId w:val="20"/></w:num>'];
  const pkg = await built(body, { nums });
  const story = await pkg.getBody();
  const items = () => story.paragraphs.map((x) => x.p);
  const before = plain(items());
  const view = ResolvedView.original([story]);
  const seen = items().map((x) => plain(view.paragraphPropertiesOf(x) ?? null));
  assert.deepEqual(plain(items()), before);
  for (const x of items()) assert.equal(x.pPr.PARENT, x);
  // Word drops an indent that is the level's and writes the level 0 the record left out (CR-002 section 29)
  assert.deepEqual(seen[0], { TYPE_NAME: 'org_docx4j_wml.PPr', numPr: { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr',
    numId: { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr.NumId', val: 20 }, ilvl: { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr.Ilvl', val: 0 } },
  rPr: { TYPE_NAME: 'org_docx4j_wml.ParaRPr', i: seen[0].rPr.i } });
  assert.deepEqual(Object.keys(seen[1].rPr).sort(), ['TYPE_NAME', 'ins'], 'the mark\'s own revision kept');
  assert.deepEqual(Object.keys(seen[2]), ['TYPE_NAME']);
  await pkg.rejectAllRevisions();
  assert.deepEqual(plain(items()[0].pPr), seen[0]);
});

test('REQ-408: content in no package reads its own w:rPrChange and w:pPrChange too', async () => {
  const pkg = await built(p(ORIGINAL) + p(r('', 'x'), `<w:pStyle w:val="Struck"/>${pChange('<w:pStyle w:val="berschrift1"/>')}`));
  const { body } = await pkg.getMainDocumentPart().getContents();
  const result = await Texts.of(body.content[0].value, { view: 'original' });
  assert.equal(PlainText.of(result), 'a;~~b~~;c;D;e;;\n');
  assert.equal((await Texts.of(body.content[1].value, { view: 'original' })).blocks[0].style, 'berschrift1');
});

test('the content API: getText\'s original view has text hidden with tracking on, and text and search stay as Office JS\'s', async () => {
  const pkg = await built(p(ORIGINAL) + p(r('', 'moved into hiding'), `<w:pStyle w:val="Hid"/>${pChange('')}`), { styles: style('Hid', HIDDEN) });
  const body = await pkg.getBody();
  const [first, second] = body.paragraphs;
  assert.equal(first.getText({ view: 'original' }), 'a;b;c;d;e;;');
  assert.equal(first.text, 'a;b;c;d;;f;');
  assert.equal(second.getText({ view: 'original' }), 'moved into hiding');
  assert.equal(second.text, '');
});

// ---------------------------------------------------------------- section 34: a label in a table cell

test('REQ-510: in Markdown a numbered or bulleted paragraph in a table cell has its label, with no text of its own too (docx4j c76369b03)', async () => {
  const tc = (...paragraphs) => `<w:tc>${paragraphs.join('')}</w:tc>`;
  const tr = (cells, trPr = '') => `<w:tr>${trPr}${cells.join('')}</w:tr>`;
  const tbl = (cols, ...rows) => `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="900"/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`;
  const plainP = (t) => p(r('', t));
  const item = (t) => (t === '' ? `<w:p><w:pPr>${numbered(20)}</w:pPr></w:p>` : p(r('', t), numbered(20)));
  const nums = ['<w:abstractNum w:abstractNumId="20"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>',
    '<w:num w:numId="20"><w:abstractNumId w:val="20"/></w:num>'];
  const parts = await built(tbl(2, tr([tc(item('')), tc(plainP('Bolt'))]), tr([tc(item('')), tc(plainP('Nut'))]), tr([tc(item('two'), item('in one')), tc(plainP(''))])), { nums });
  assert.equal(await markdown(parts), '|1. |Bolt|\n|---|---|\n|2. |Nut|\n|3. two<br>4. in one||\n');
  assert.equal(await markdown(parts, { list_labels: false }), '||Bolt|\n|---|---|\n||Nut|\n|two<br>in one||\n');

  // the list goes on across the table, with no number missing
  const across = await built(p(r('', 'before'), numbered(20)) + tbl(1, tr([tc(item('in a cell'), p(r('', 'dot'), numbered(1)))])) + p(r('', 'after'), numbered(20)), { nums });
  assert.equal(await markdown(across), '1. before\n\n|2. in a cell<br>\u2022 dot|\n|---|\n\n3. after\n');

  // a header of two rows, one of its cells only a number
  const header = '<w:trPr><w:tblHeader/></w:trPr>';
  const headed = await built(tbl(1, tr([tc(plainP('Part'))], header), tr([tc(item(''))], header), tr([tc(plainP('body'))])), { nums });
  assert.equal(await markdown(headed), '|Part / 1. |\n|---|\n|body|\n');
});
