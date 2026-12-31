// CR-001 sections 32 and 33: the number formats, held to every label of Word 365's in the rounds core-ts-number-formats and core-ts-numfmt-2
// (test/number-formats/), through the text model as a document's own lists, and past what a list can hold.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { PlainText, Texts, WordprocessingMLPackage, setLogger } from '../dist/index.mjs';
import { formatValue, formatterFor, registeredFormats } from '../dist/model/listnumbering/formats.mjs';

const dir = join(dirname(fileURLToPath(import.meta.url)), 'number-formats');
const read = (name) => readFileSync(join(dir, name));
const FILES = ['nf1-counting-a', 'nf2-counting-b', 'nf3-letters-a', 'nf4-letters-b', 'nf5-letters-c', 'nf6-letters-d', 'nf7-control', 'nf8-sample',
  'nw1-letters', 'nw2-counted', 'nw3-words', 'nw4-digits', 'nw5-sample'];

test('the files are the round\'s, unedited', () => {
  const sums = read('SHA1SUMS').toString().trim().split('\n').map((l) => l.split(/\s+/));
  assert.equal(sums.length, FILES.length * 2);
  for (const [sum, name] of sums) assert.equal(createHash('sha1').update(read(name)).digest('hex'), sum, name);
});

/** Lines, without the marks that steer the display alone (U+200C by an Arabic letter, U+200F by a Hebrew one), which are left out here. */
const lines = (text) => text.replace(/^\uFEFF/, '').split(/\r\n?|\n/).map((l) => l.replace(/[\u200c\u200f]/g, '').trimEnd()).filter(Boolean);

test("every label of the round is Word's, but for the space Word writes for a 0 no letter counts", async () => {
  let labels = 0;
  const zeros = new Set();
  for (const name of FILES) {
    const word = lines(read(`${name}-word365.txt`).toString('utf8'));
    const ours = lines(PlainText.of(await Texts.of(await WordprocessingMLPackage.load(new Uint8Array(read(`${name}.docx`))))));
    assert.equal(ours.length, word.length, name);
    let format = '';
    word.forEach((line, i) => {
      if (line.startsWith('FORMAT ')) format = line.slice(7);
      if (line.startsWith('[')) labels++;
      if (line === '[ ] 0' && ours[i] === '[] 0') zeros.add(format);
      else assert.equal(ours[i], line, `${name} ${format}`);
    });
  }
  assert.equal(labels, 27639);
  assert.deepEqual([...zeros].sort(), ['hindiConsonants', 'hindiVowels', 'lowerLetter', 'lowerRoman', 'russianLower', 'russianUpper', 'thaiLetters', 'upperLetter', 'upperRoman']);
});

test("a number no list reaches: the rule goes on where it can, and is decimal where it can't", () => {
  const warnings = [];
  setLogger({ warn: (m) => warnings.push(m) });
  try {
    assert.equal(formatValue('taiwaneseCountingThousand', 99999), '九萬九千九百九十九');
    assert.equal(formatValue('taiwaneseCountingThousand', 100000), '100000');
    assert.equal(formatValue('thaiCounting', 100000), '100000');
    assert.equal(formatValue('ideographDigital', 123456), '一二三四五六');
    assert.equal(formatValue('hebrew2', 392 * 1000), 'ת'.repeat(17) + 'צ');
  } finally {
    setLogger();
  }
  // none throws anything but a RangeError for a number below nothing
  for (const format of registeredFormats()) {
    try { assert.equal(typeof formatterFor(format)(-1), 'string', format); } catch (e) { if (!(e instanceof RangeError)) throw e; }
  }
});
