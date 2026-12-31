// CR-001 section 29: a list's custom number format, `w:numFmt w:val="custom"` with its `w:format`, and the mc:AlternateContent
// Word writes around it in a w:lvl (docx4j CR-088 part 3, 6ccfaaa53 and 936cc3ccb). docx4j's `CustomNumberFormatTest` mirrored, on
// its three documents (custom-num-fmt/, with a SHA-1 manifest): the labels are Word 365's, from its PDFs of them. Then this
// package's own: the setters that replace a format, the text model and Markdown.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import {
  WordprocessingMLPackage, formatValue, customFormatterFor, formatterFor, numFmtOf, resetWarnings, setLogger, deepCopyAsSync, Texts, PlainText,
  MarkdownExporter,
} from '../dist/index.mjs';

const dir = new URL('custom-num-fmt/', import.meta.url);
const read = async (name) => new Uint8Array(await readFile(new URL(name, dir)));
const LOADS = [{}, { mcePreprocess: true }];
const load = async (name, options) => WordprocessingMLPackage.load(await read(name), options);
const numberingPart = (pkg) => [...pkg.parts].find((p) => p.partName.name === '/word/numbering.xml');
const numbering = async (pkg) => { const c = await numberingPart(pkg).getContents(); return c.value ?? c; };
const levelOf = async (pkg, n) => (await numbering(pkg)).abstractNum[n].lvl[0];
const numberingXml = (docx) => strFromU8(unzipSync(docx)['word/numbering.xml']);
/** The numbered paragraphs' labels, in order. */
const labels = async (pkg) => [...(await pkg.getBody()).listLabels().values()].map((l) => l.listString);

/** Quiets the decimal fallback's console line, and gives what it said. */
async function quietly(fn) {
  const warnings = [];
  resetWarnings();
  setLogger({ warn: (m) => warnings.push(m) });
  try { await fn(); } finally { setLogger(); resetWarnings(); }
  return warnings;
}

const W14_LABELS = [
  '001.', '002.', '003.', '009.', '010.', '011.', '099.', '100.', '101.', '999.', '1000.', '1001.',
  '001.', '002.', '003.', '01.', '02.', '03.', '99.', '100.', '101.',
  '0001.', '0002.', '0003.', '0999.', '1000.', '1001.',
  '00001.', '00002.', '00003.', '09999.', '10000.', '10001.'];

test('the documents are docx4j\'s', async () => {
  const manifest = JSON.parse(await readFile(new URL('manifest.json', dir), 'utf8'));
  for (const { name, sha1 } of manifest.files) assert.equal(createHash('sha1').update(await read(name)).digest('hex'), sha1, name);
});

test("CustomNumberFormatTest: Word's form is kept and numbered, as read and as saved", async () => {
  let pkg = await load('custom-w14.docx');
  for (let pass = 0; pass < 2; pass++) {
    const lvl = await levelOf(pkg, 0);
    assert.equal(lvl.numFmt, undefined);
    assert.equal(lvl.alternateContent.choice.length, 1);
    const custom = lvl.alternateContent.choice[0].any[0].value;
    assert.deepEqual([custom.val, custom.format], ['custom', '001, 002, 003, ...']);
    assert.equal(lvl.alternateContent.fallback.any[0].value.val, 'decimal');
    assert.equal(numFmtOf(lvl), custom);
    assert.deepEqual(await labels(pkg), W14_LABELS);

    (await levelOf(pkg, 0)).lvlJc.val = 'right'; // changed, so written anew
    const saved = await pkg.save();
    const xml = numberingXml(saved);
    assert.match(xml, /xmlns:w14=/);
    assert.equal(xml.split(/<w:start [^>]*\/><mc:AlternateContent[ >].*?<\/mc:AlternateContent><w:lvlText/).length, 12, 'in its place in the level, all 11');
    pkg = await WordprocessingMLPackage.load(saved);
  }
  // resolved, the Choice is the level's own w:numFmt
  const resolved = await load('custom-w14.docx', { mcePreprocess: true });
  const lvl = await levelOf(resolved, 0);
  assert.deepEqual([lvl.numFmt.val, lvl.numFmt.format, lvl.alternateContent], ['custom', '001, 002, 003, ...', undefined]);
  assert.deepEqual(await labels(resolved), W14_LABELS);
});

test('CustomNumberFormatTest: a bare custom is kept and numbered', async () => {
  for (const options of LOADS) {
    const pkg = await load('custom-bare.docx', options);
    const lvl = await levelOf(pkg, 0);
    assert.equal(lvl.numFmt.val, 'custom');
    assert.deepEqual(await labels(pkg), ['001.', '002.', '003.', '099.', '100.', '101.']);
    lvl.lvlJc.val = 'right';
    const xml = numberingXml(await pkg.save());
    assert.match(xml, /w:val="custom"/);
    assert.match(xml, /w:format="001, 002, 003, \.\.\."/);
  }
});

test("CustomNumberFormatTest: Word draws a format it doesn't know in decimal, not as the Fallback, upperRoman here", async () => {
  for (const options of LOADS) {
    const warnings = await quietly(async () => {
      const got = await labels(await load('custom-unknown-w14.docx', options));
      assert.equal(got.length, 30);
      for (let list = 0; list < 10; list++) {
        // the fourth is the CJK one, which Word knows
        assert.deepEqual(got.slice(3 * list, 3 * list + 3), list === 3 ? ['一.', '二.', '三.'] : ['1.', '2.', '3.'], `list ${list}`);
      }
    });
    assert.equal(warnings.length, 9, 'one a format');
    assert.match(warnings[0], /^custom numFmt with 'a, b, c, \.\.\.', which Word doesn't know either; decimal labels used \(first at numId \d+ ilvl 0\)/);
  }
});

test('CustomNumberFormatTest: no w:format, bahtText and dollarText are decimal', async () => {
  const warnings = await quietly(() => {
    assert.equal(formatValue('custom', 21), '21');
    assert.equal(formatValue('custom', 22), '22');
    assert.equal(formatValue('bahtText', 21), '21');
    assert.equal(formatValue('dollarText', 21), '21');
    // a w:format can be any string, so no more than a hundred are named, and they take no other format's warning
    for (let i = 0; i < 200; i++) assert.equal(formatValue('custom', 1, undefined, `made up ${i}`), '1');
    assert.equal(formatValue('koreanDigital', 3), '삼');
  });
  assert.equal(warnings.filter((w) => w.startsWith('custom')).length, 100);
  assert.match(warnings[0], /^custom numFmt with no w:format/);
  assert.equal(warnings.length, 102);
});

const check = (format, ...pairs) => {
  const f = customFormatterFor(format);
  assert.ok(f, format);
  for (let i = 0; i < pairs.length; i += 2) assert.equal(f(pairs[i]), pairs[i + 1], `${format} ${pairs[i]}`);
};

test('CustomNumberFormatTest: Greek numerals', () => {
  check('α, β, γ, ...', 1, 'α', 5, 'ε', 6, 'στ', 7, 'ζ', 10, 'ι', 16, 'ιστ', 19, 'ιθ', 20, 'κ', 70, 'ο', 80, 'π', 90, 'ϟ',
    98, 'ϟη', 100, 'ρ', 101, 'ρα', 200, 'σ', 300, 'τ', 500, 'φ', 800, 'ω', 900, 'ϡ', 999, 'ϡϟθ',
    1000, ',α', 1001, ',αα', 2000, ',β', 9999, ',θϡϟθ', 10000, 'α', 19998, ',θϡϟθ', 20000, 'β', 32766, ',βψξθ');
  check('Α, Β, Γ, ...', 1, 'Α', 6, 'ΣΤ', 90, 'Ϟ', 900, 'Ϡ', 1001, ',ΑΑ', 32764, ',ΒΨΞΖ');
});

test('CustomNumberFormatTest: the Turkish and Bulgarian alphabets, and zeros', () => {
  check('a, ç, ĝ, ...', 1, 'a', 4, 'ç', 9, 'ğ', 11, 'ı', 12, 'i', 29, 'z', 30, 'aa', 58, 'zz', 98, 'ıııı', 1000, 'kkkkk');
  check('A, Ç, Ĝ, ...', 4, 'Ç', 11, 'I', 12, 'İ', 1000, 'KKKKK');
  check('а, й, к, ...', 1, 'а', 10, 'й', 11, 'к', 27, 'ъ', 28, 'ю', 29, 'я', 30, 'аа', 1000, 'ннннн', 871, 'а');
  assert.equal(customFormatterFor('а, й, к, ...')(870).length, 30);
  check('001, 002, 003, ...', 0, '000');
  assert.equal(formatterFor('lowerLetter')(26 * 40), 'z'.repeat(10), 'as a to z does (CR-001 section 32), where docx4j has 40 of them');
});

test('CustomNumberFormatTest: Japanese counting, the custom format and japaneseCounting alike', () => {
  const rows = [1, '一', 10, '十', 11, '十一', 20, '二十', 99, '九十九', 100, '百', 101, '百一', 110, '百十',
    200, '二百', 999, '九百九十九', 1000, '千', 1111, '千百十一', 2000, '二千', 9999, '九千九百九十九', 10000, '一万',
    10010, '一万十', 11000, '一万一千', 11111, '一万一千百十一', 20001, '二万一', 32766, '三万二千七百六十六'];
  check('一, 二, 三, ...', ...rows);
  for (let i = 0; i < rows.length; i += 2) assert.equal(formatValue('japaneseCounting', rows[i]), rows[i + 1]);
  assert.throws(() => customFormatterFor('一, 二, 三, ...')(100000), RangeError);
});

test("CustomNumberFormatTest: an instance's overriding w:lvl may have either form", async () => {
  for (const options of LOADS) {
    const pkg = await load('custom-w14.docx', options);
    const part = await numbering(pkg);
    const lvl = deepCopyAsSync(await levelOf(pkg, 7), 'org_docx4j_wml.Lvl'); // four digits
    lvl.ilvl = 0;
    part.num[0].lvlOverride = [{ TYPE_NAME: 'org_docx4j_wml.Numbering.Num.LvlOverride', ilvl: 0, lvl }];
    const saved = await pkg.save();
    assert.match(numberingXml(saved), /<w:lvlOverride.*0001, 0002, 0003, \.\.\..*<\/w:lvlOverride>/);
    assert.equal((await labels(await WordprocessingMLPackage.load(saved, options)))[0], '0001.');
  }
});

test("setting a level's numbering replaces Word's custom format, both branches of it", async () => {
  for (const set of [(list) => list.setLevelNumbering(0, 'UpperRoman'), (list) => list.setLevelBullet(0, 'Solid')]) {
    const pkg = await load('custom-w14.docx');
    const body = await pkg.getBody();
    const list = body.lists[0];
    set(list);
    const lvl = await levelOf(pkg, 0);
    assert.equal(lvl.alternateContent, undefined);
    assert.equal(numFmtOf(lvl), lvl.numFmt);
    const xml = numberingXml(await pkg.save());
    assert.equal(xml.match(/<mc:AlternateContent/g).length, 10, "the other ten levels' are left");
    assert.match((await labels(pkg))[0], /^(I\.|\uf0b7)$/);
  }
});

test('the text model and plain text give the custom labels, and Markdown an ordered list, by either load', async () => {
  for (const options of LOADS) {
    const pkg = await load('custom-w14.docx', options);
    const result = await Texts.of(pkg, { list_labels: true });
    const numbered = result.blocks.filter((b) => b.numbering !== undefined);
    assert.deepEqual(numbered.map((b) => b.listLabel), W14_LABELS.map((label) => `${label}\t`));
    assert.deepEqual([numbered[0].numbering.format, numbered[3].numbering.value], ['custom', 9]);
    assert.match(PlainText.of(result), /^001\.\titem 1$/m);
    // a level whose format the read had lost was a bullet list
    assert.match(await MarkdownExporter.export(pkg), /^1\. item 1\n2\. item 2\n3\. item 3$/m);
  }
});
