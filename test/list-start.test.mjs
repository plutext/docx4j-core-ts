// CR-001 section 30: a list level with no w:start counts from 0, as in Word, and a count of 0 in letters or roman numerals has
// no numeral. Held to Word 365's text of docx4j-python's round cr033-l (test/list-start/), and to docx4j's LevelWithoutStartTest,
// whose expected labels are Word's too. Section 31: 0 in every number format, and w:isLgl, held to the portfolio's round wd116.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { MarkdownExporter, PlainText, Texts, WordprocessingMLPackage } from '../dist/index.mjs';

const dir = join(dirname(fileURLToPath(import.meta.url)), 'list-start');
const bytes = (name) => new Uint8Array(readFileSync(join(dir, name)));
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

test("the files are Word's and docx4j-python's, unedited", () => {
  const sums = readFileSync(join(dir, 'SHA1SUMS'), 'utf8').trim().split('\n').map((l) => l.split(/\s+/));
  assert.equal(sums.length, 10);
  for (const [sum, name] of sums) assert.equal(createHash('sha1').update(bytes(name)).digest('hex'), sum, name);
});

/** Lines that hold something, white space as one space. */
const lines = (text) => text.replace(/^\uFEFF/, '').split(/\r\n?|\n/).map((l) => l.replace(/\s+/g, ' ').trim()).filter(Boolean);
const ours = async (name) => lines(PlainText.of(await Texts.of(await WordprocessingMLPackage.load(bytes(`${name}.docx`)))));
const words = (name) => lines(readFileSync(join(dir, `${name}-word365.txt`), 'utf8'));

test("every line of Word's two files is Word's", async () => {
  for (const [name, count] of [['ask-start', 152], ['ask-absent-level', 14]]) {
    assert.equal(words(name).length, count);
    assert.deepEqual(await ours(name), words(name), name);
  }
});

test('a w:start with no value is 1, never NaN; Word repairs such a file by dropping the whole numbering part', async () => {
  const [text, word] = [await ours('ask-start-no-val'), words('ask-start-no-val')];
  assert.deepEqual(text.map((l, i) => (l === word[i] ? '' : `${l} | ${word[i]}`)).filter(Boolean), ['1.1. under a | 1. under a', '1.2. under b | 2. under b']);
});

const lvl = (ilvl, numFmt, text, start) => `<w:lvl w:ilvl="${ilvl}">${start === undefined ? '' : `<w:start w:val="${start}"/>`}<w:numFmt w:val="${numFmt}"/><w:lvlText w:val="${text}"/></w:lvl>`;

/** A package whose w:num 1 has these levels and overrides, with a paragraph at each of `ilvls`. */
async function listOf(levels, overrides, ilvls) {
  const made = await WordprocessingMLPackage.createPackage();
  await (await made.getBody()).insertParagraph('x', 'End').startNewList();
  const parts = unzipSync(await made.save());
  parts['word/numbering.xml'] = strToU8(`<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>${levels}</w:abstractNum>`
    + `<w:num w:numId="1"><w:abstractNumId w:val="0"/>${overrides}</w:num></w:numbering>`);
  parts['word/document.xml'] = strToU8(`<w:document ${W}><w:body>${ilvls.map((i) =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="${i}"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`).join('')}</w:body></w:document>`);
  return WordprocessingMLPackage.load(zipSync(parts));
}

/** The paragraphs' labels by the text model and the content API, which must agree. */
async function labels(levels, overrides, ...ilvls) {
  const pkg = await listOf(levels, overrides, ilvls);
  const text = (await Texts.of(pkg)).blocks.map((b) => b.listLabel.trimEnd());   // with what follows the label, a tab
  await pkg.getPropertyResolver();
  assert.deepEqual([...(await pkg.getBody()).listLabels().values()].map((l) => l.listString), text);
  return text.join(' ');
}
const two = (start0, start1) => lvl(0, 'decimal', '%1.', start0) + lvl(1, 'decimal', '%1.%2.', start1);

test("docx4j's LevelWithoutStartTest", async () => {
  // decimal
  assert.equal(await labels(lvl(0, 'decimal', '%1.'), '', 0, 0), '0. 1.');
  assert.equal(await labels(lvl(0, 'decimal', '%1.', 0), '', 0, 0), '0. 1.');
  assert.equal(await labels(lvl(0, 'decimal', '%1.', 1), '', 0, 0), '1. 2.');
  // lettersAndRomanHaveNoZero
  for (const start of [undefined, 0]) {
    for (const [format, one] of [['upperLetter', 'A'], ['lowerLetter', 'a'], ['upperRoman', 'I'], ['lowerRoman', 'i']]) {
      assert.equal(await labels(lvl(0, format, '%1.', start), '', 0, 0), `. ${one}.`, `${format} ${start}`);
    }
  }
  // aSecondLevelAndItsRestart
  assert.equal(await labels(two(1), '', 0, 1, 1, 0, 1), '1. 1.0. 1.1. 2. 2.0.');
  assert.equal(await labels(two(), '', 0, 1, 1, 0, 1), '0. 0.0. 0.1. 1. 1.0.');
  assert.equal(await labels(two(), '', 1, 1, 0, 1), '0.0. 0.1. 1. 1.0.', 'no item of the first level before');
  // overrides
  const without = lvl(0, 'decimal', '%1)');
  assert.equal(await labels(lvl(0, 'decimal', '%1.', 5), `<w:lvlOverride w:ilvl="0">${without}</w:lvlOverride>`, 0, 0), '5) 6)', "the abstract level's start is kept");
  assert.equal(await labels(lvl(0, 'decimal', '%1.', 5), `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="9"/>${without}</w:lvlOverride>`, 0, 0), '9) 10)');
  assert.equal(await labels(lvl(0, 'decimal', '%1.'), '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>', 0, 0), '5. 6.');
});

test("an item's place in its list, a restart, and Markdown go by where the level starts", async () => {
  const pkg = await listOf(two(), '', [0, 1, 1, 0]);
  await pkg.getPropertyResolver();
  const body = await pkg.getBody();
  assert.deepEqual([...body.listLabels().values()].map((l) => l.siblingIndex), [0, 0, 1, 1]);
  // a restart begins the list where it began, at 0
  const [, , , last] = body.paragraphs;
  await last.restartList();
  assert.deepEqual([...body.listLabels().values()].map((l) => l.listString), ['0.', '0.0.', '0.1.', '0.']);
  assert.match(strFromU8(unzipSync(await pkg.save())['word/numbering.xml']), /<w:startOverride w:val="0"\/>/);
  const created = pkg.numbering.restart(1);
  assert.match(strFromU8(unzipSync(await pkg.save())['word/numbering.xml']), new RegExp(`<w:num w:numId="${created}">.*?<w:startOverride w:val="0"/>`));
  assert.match(await MarkdownExporter.export(await listOf(two(1), '', [0, 0])), /1\. +x\n/);
});

test('a level a list method adds states its start, 1, so that Word counts it from there', async () => {
  const added = {
    setLevelNumbering: (list) => list.setLevelNumbering(1, 'Arabic'),
    setLevelBullet: (list) => list.setLevelBullet(1, 'Solid'),
    setLevelIndents: (list) => list.setLevelIndents(1, 36, -18),
    setLevelAlignment: (list) => list.setLevelAlignment(1, 'Centered'),
    setLevelStartingNumber: (list) => list.setLevelStartingNumber(1, 4),
  };
  for (const [name, set] of Object.entries(added)) {
    const pkg = await listOf(lvl(0, 'decimal', '%1.', 1), '', [0, 0]);
    await pkg.getPropertyResolver();
    set((await pkg.getBody()).paragraphs[0].list);
    const xml = strFromU8(unzipSync(await pkg.save())['word/numbering.xml']);
    assert.match(xml, new RegExp(`<w:lvl w:ilvl="1"[^>]*><w:start w:val="${name === 'setLevelStartingNumber' ? 4 : 1}"/>`), name);
  }
  // one that is there and states none is left so: Word counts it from 0, and so do we
  const pkg = await listOf(two(1), '', [0, 1]);
  await pkg.getPropertyResolver();
  (await pkg.getBody()).paragraphs[0].list.setLevelNumbering(1, 'Arabic', [0, '-', 1]);
  assert.deepEqual([...(await pkg.getBody()).listLabels().values()].map((l) => l.listString), ['1.', '1-0']);
});

// ---------------------------------------------------------------- section 31: the portfolio's round wd116

/** Formats this package writes in decimal, with no formatter for them; Word's labels for 0, 1 and 2 are all that was measured. */
const IN_DECIMAL = ['thaiCounting', 'hindiCounting', 'vietnameseCounting', 'ideographDigital', 'japaneseLegal', 'japaneseDigitalTenThousand', 'koreanDigital', 'koreanCounting',
  'koreanDigital2', 'ideographLegalTraditional', 'taiwaneseCounting', 'taiwaneseCountingThousand', 'taiwaneseDigital'];
/** The same, where Word's label for 0 is ours, `0`, or nothing, as ours, and only 1 and 2 differ. */
const COUNTS_IN_DECIMAL = ['hebrew2', 'arabicAbjad', 'hindiVowels', 'hindiConsonants', 'decimalEnclosedFullstop', 'decimalEnclosedParen', 'aiueo', 'iroha', 'aiueoFullWidth', 'irohaFullWidth',
  'ganada', 'chosung', 'koreanLegal', 'ideographEnclosedCircle', 'ideographTraditional', 'ideographZodiac', 'ideographZodiacTraditional'];

test("a count of 0 in every number format: Word's label, but for the formats written in decimal here", async () => {
  // Word puts a zero-width non-joiner by an Arabic letter, and a right-to-left mark before a Hebrew one
  const plain = (all) => all.map((l) => l.replace(/[\u200b-\u200f]/g, ''));
  const [text, word] = [plain(await ours('zero-formats')), plain(words('zero-formats'))];
  assert.equal(text.length, word.length);
  const differ = new Map();
  let format = '';
  let same = 0;
  for (const [i, line] of word.entries()) {
    const item = / (zero|one|two)$/.exec(line);
    if (!item) { format = line; assert.equal(text[i], line); continue; }
    if (text[i] === line) { same++; continue; }
    if (!differ.has(format)) differ.set(format, []);
    differ.get(format).push(item[1]);
    assert.match(text[i], /^[012]\. /, `${format}: ${text[i]}, Word ${line}`);
  }
  const expected = [...IN_DECIMAL.map((f) => [f, ['zero', 'one', 'two']]), ...COUNTS_IN_DECIMAL.map((f) => [f, ['one', 'two']])];
  assert.deepEqual([...differ].sort(), expected.sort());
  assert.equal(same, 104);
});

test("w:isLgl: a level's own number in capital letters is decimal too, as in Word; and what a deeper level inherits from a 0", async () => {
  const [text, word] = [await ours('zero-inherited'), words('zero-inherited')];
  assert.equal(text.length, word.length);
  // two levels at 0, both in letters: Word has a space where each numeral would be
  assert.deepEqual(word.flatMap((l, i) => (l === text[i] ? [] : [[l, text[i]]])), [['. . under a', '.. under a'], ['A. . under c', 'A.. under c']]);
  const legal = (format, start) => `<w:lvl w:ilvl="1"><w:start w:val="${start}"/><w:numFmt w:val="${format}"/><w:isLgl/><w:lvlText w:val="%1.%2"/></w:lvl>`;
  assert.equal(await labels(lvl(0, 'upperRoman', '%1', 1) + legal('upperLetter', 1), '', 0, 1, 1), 'I 1.1 1.2');
  // its own number in the others stays: decimalZero as Word's round has it, small letters and roman not measured
  assert.equal(await labels(lvl(0, 'upperRoman', '%1', 1) + legal('decimalZero', 1), '', 0, 1), 'I 1.01');
  assert.equal(await labels(lvl(0, 'upperRoman', '%1', 1) + legal('lowerLetter', 1), '', 0, 1), 'I 1.a');
  assert.equal(await labels(lvl(0, 'upperRoman', '%1', 1) + legal('lowerRoman', 1), '', 0, 1), 'I 1.i');
});
