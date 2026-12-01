// CR-036 phase 3 (section 2.6.5): the metafile reader, docx4j's InspectImages.metafileText ported under D13 (a) (POI's
// framing and its reading of the text, font, select and delete records; every other record read past by its size), held
// to docx4j's own answers. test/metafiles/ holds docx4j's metafiles that hold text by docx4j's answer or that its decoder
// refuses, copied unedited with a SHA-1 manifest, and docx4j-answers.json, what docx4j 17.3.6 answers for all 80 of its
// metafiles (test/java's MetafileHarness). build.mjs builds metafiles in memory around each rule, and
// docx4j-built-answers.json is docx4j's answer for those exact bytes. A file docx4j refuses for a record this reader
// reads past (D13's difference) is listed by name and asserted as that difference.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync } from 'fflate';
import { metafileText, isWmf } from '../dist/model/text/InspectImages.mjs';
import { table } from './text-extraction/conformance.mjs';
import { CASES, fileName } from './metafiles/build.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const dir = join(here, 'metafiles');
const manifest = JSON.parse(readFileSync(join(dir, 'manifest.json'), 'utf8'));
const answers = JSON.parse(readFileSync(join(dir, 'docx4j-answers.json'), 'utf8'));
const built = JSON.parse(readFileSync(join(dir, 'docx4j-built-answers.json'), 'utf8'));
const sha1 = (b) => createHash('sha1').update(b).digest('hex');

/** The reader's answer: its lines, or that it refuses (its message). */
async function read(bytes) {
  try {
    return { lines: await metafileText(bytes) };
  } catch (e) {
    assert.ok(e instanceof Error, 'a refusal is an Error');
    return { refused: e.message };
  }
}

/** docx4j's answer as the harness wrote it: its lines, or that it threw. */
const docx4j = (entry) => (entry.throws !== undefined ? { refused: entry.throws.class + ': ' + entry.throws.message } : { lines: entry.lines });

/** The same answer: the same lines, character for character, or both refusing. */
const agree = (a, b) => (a.refused !== undefined && b.refused !== undefined)
  || (a.lines !== undefined && b.lines !== undefined && JSON.stringify(a.lines) === JSON.stringify(b.lines));

/**
 * docx4j's corpus files both refuse, where the record POI refuses at is one this reader reads past by its size (D13 (a)),
 * so this reader refuses later in the file or for another reason: docx4j's message, and this reader's.
 */
const REFUSED_ELSEWHERE = {
  // a META_DIBCREATEPATTERNBRUSH's brush style POI has no value for; read past here, then a function POI doesn't know
  'clusterfuzz-testcase-minimized-6701721724125184.wmf': [/Could not read brush-style 67/, /^unexpected record type: 1$/],
  // an EMR_BITBLT whose dx-free bitmap offsets POI refuses; read past here by its size, which runs past the file
  'clusterfuzz-testcase-minimized-POIFileHandlerFuzzer-5318384433823744.emf': [/Invalid value for undefinedSpace2/, /^Unexpected end-of-file$/],
  // an EMR_ALPHABLEND POI reads to the file's end; its size here, past Integer.MAX_VALUE, is a negative skip
  'clusterfuzz-testcase-minimized-POIFileHandlerFuzzer-6466833057382400.emf': [/Unexpected end-of-file/, /^Skip count must be non-negative/],
};

/** The built cases where this reader and docx4j differ (D13's difference): docx4j's refusal, and this reader's lines. */
const D13_DIFFERENCES = {
  'wmf-dib-brush-style-67': [/IllegalArgumentException: Could not read brush-style 67/, ['after the brush']],
  'emf-polyline-past-its-size': [/Record limit exceeded - readBytes: 60 \/ remBytes: 28/, ['after the polyline']],
};

test("the metafiles and docx4j's answers are as the manifest has them", () => {
  for (const { name, sha1: expected } of manifest.files) assert.equal(sha1(readFileSync(join(dir, name))), expected, name);
});

test("docx4j's answers: 17.3.6 from Maven Central over the 80 metafiles, and every one with text or refused copied", () => {
  for (const a of [answers, built]) {
    assert.equal(a.header.harnessVersion, '1');
    assert.equal(a.header.docx4jVersion, 'docx4j-core-17.3.6.jar');
    assert.equal(a.header.docx4jCoreJarSha256, '712f549dcbf57df8');
    assert.equal(a.header.docx4jCommit, '4afcf4be84a029a4eacb432e2ae3bb7a45d8bf7a');
  }
  assert.equal(answers.metafiles.length, 80);
  const withText = answers.metafiles.filter((e) => e.lines !== undefined && e.lines.length > 0);
  const refused = answers.metafiles.filter((e) => e.throws !== undefined);
  assert.equal(withText.length, 21);
  assert.equal(refused.length, 10);
  const copied = new Set(manifest.files.filter((f) => f.from !== undefined).map((f) => f.sha1));
  for (const e of [...withText, ...refused]) assert.ok(copied.has(e.sha1), 'copied: ' + e.path);
  for (const e of answers.metafiles) {
    if (e.throws === undefined && e.lines.length === 0) assert.ok(!copied.has(e.sha1), 'no text, not copied: ' + e.path);
  }
  assert.equal(copied.size, 21);
});

test("each copied metafile reads as docx4j reads it: its lines exactly, or both refuse", async () => {
  const byHash = new Map(manifest.files.filter((f) => f.from !== undefined).map((f) => [f.sha1, f.name]));
  let compared = 0;
  for (const e of answers.metafiles) {
    const name = byHash.get(e.sha1);
    if (name === undefined) continue;
    const bytes = new Uint8Array(readFileSync(join(dir, name)));
    assert.equal(isWmf(bytes), e.format === 'wmf', name);
    const theirs = docx4j(e);
    const ours = await read(bytes);
    assert.ok(agree(ours, theirs), `${e.path}: docx4j ${JSON.stringify(theirs)}, here ${JSON.stringify(ours)}`);
    const elsewhere = REFUSED_ELSEWHERE[name];
    if (elsewhere !== undefined) {
      assert.match(theirs.refused, elsewhere[0], name);
      assert.match(ours.refused, elsewhere[1], name);
    }
    compared++;
  }
  assert.equal(compared, 31); // the 31 of the 80 entries whose content is copied
});

test("the built metafiles: docx4j's answers are for these bytes, and each is read as docx4j reads it but D13's two", async () => {
  const byPath = new Map(built.metafiles.map((e) => [e.path, e]));
  assert.equal(byPath.size, Object.keys(CASES).length);
  for (const name of Object.keys(CASES)) {
    const e = byPath.get(fileName(name));
    assert.ok(e !== undefined, name);
    assert.equal(sha1(CASES[name]), e.sha1, `${name}: docx4j-built-answers.json is for other bytes; rerun the harness`);
    const theirs = docx4j(e);
    const ours = await read(CASES[name]);
    const difference = D13_DIFFERENCES[name];
    if (difference !== undefined) {
      assert.match(theirs.refused ?? '', difference[0], name);
      assert.deepEqual(ours, { lines: difference[1] }, name);
    } else {
      assert.ok(agree(ours, theirs), `${name}: docx4j ${JSON.stringify(theirs)}, here ${JSON.stringify(ours)}`);
    }
  }
});

/** The case's lines, which must be docx4j's too (the test above). */
const linesOf = async (name) => {
  const r = await read(CASES[name]);
  assert.ok(r.lines !== undefined, `${name} refused: ${r.refused}`);
  return r.lines;
};
const refuses = async (name) => assert.ok((await read(CASES[name])).refused !== undefined, `${name} is read`);

test('the object table: a WMF object takes the lowest free slot, an EMF font the slot it names, a stock font is ANSI', async () => {
  // a pen in slot 0, a font in 1, slot 0 freed: the Greek font takes slot 0
  assert.deepEqual(await linesOf('wmf-lowest-free-slot'), ['Αβγ']);
  // a deleted slot selects nothing: the font selected before stays
  assert.deepEqual(await linesOf('wmf-deleted-slot'), ['Αβγ']);
  // a pen or brush selected leaves the font
  assert.deepEqual(await linesOf('wmf-other-object-selected'), ['Αβγ', 'Αβγ']);
  // fonts in slots 5 and 2; slot 5 deleted, then selected: nothing changes
  assert.deepEqual(await linesOf('emf-font-slots'), ['Αβγ', 'Áâã', 'Αβγ']);
  // SYSTEM_FONT and DEFAULT_GUI_FONT are ANSI; WHITE_BRUSH, a stock object that isn't a font, leaves the font
  assert.deepEqual(await linesOf('emf-stock-font'), ['Αβγ', 'Áâã', 'Αβγ', 'Áâã']);
  // only fonts enter docx4j's EMF table: a pen naming a font's slot leaves the font there
  assert.deepEqual(await linesOf('emf-pen-in-a-font-slot'), ['Αβγ']);
});

test('a SYMBOL font: its 8-bit records are left out, EMR_EXTTEXTOUTW is kept (section 2.6.3, decided (a))', async () => {
  assert.deepEqual(await linesOf('wmf-symbol'), ['ghi']);
  assert.deepEqual(await linesOf('emf-symbol'), ['W kept']);
});

test('ETO_GLYPH_INDEX: a glyph-index record is left out, WMF and EMF, A and W', async () => {
  assert.deepEqual(await linesOf('wmf-glyph-index'), ['chars']);
  assert.deepEqual(await linesOf('emf-glyph-index'), ['wide chars']);
});

test("the line rule: trailing NULs dropped, a NUL within kept, a line of Java's white space only left out", async () => {
  assert.deepEqual(await linesOf('wmf-trailing-nuls'), ['AB', 'A\u0000B', 'CD']);
  assert.deepEqual(await linesOf('emf-trailing-nuls'), ['EF', 'G\u0000H']);
  // a no-break space and an ideographic one: Character.isWhitespace is false for U+00A0, U+2007 and U+202F, true for
  // U+001C, U+2003, U+2028, U+205F and U+3000; U+0085 and U+180E are not white space in Java 21
  assert.deepEqual(await linesOf('wmf-white-space'), [' ', ' A']);
  assert.deepEqual(await linesOf('emf-white-space'), [' ', ' ', '\u0085', '᠎']);
});

test("META_EXTTEXTOUT: the rectangle read only where the options name one and the record has room; the pad byte decoded, the text cut in characters", async () => {
  assert.deepEqual(await linesOf('wmf-ext-rectangle'), ['clipped', 'opaque']);
  // ETO_OPAQUE with no rectangle and no room for one: the string follows the options
  assert.deepEqual(await linesOf('wmf-ext-rectangle-no-room'), ['abc']);
  // with eight bytes of string the record has room by its size, so they are read as the rectangle and the string runs on
  await refuses('wmf-ext-rectangle-room-by-size');
  // the pad byte X is decoded with the string and cut off by the count; META_TEXTOUT's bytes are cut first
  assert.deepEqual(await linesOf('wmf-ext-pad-byte'), ['abc', 'abc', 'abc']);
  // in Shift_JIS three bytes are two characters, so the count of 3 keeps the pad byte as a third
  assert.deepEqual(await linesOf('wmf-ext-pad-byte-dbcs'), ['あAZ', 'あA']);
  assert.deepEqual(await linesOf('wmf-standard-header'), ['no placeable header']);
  // EMR_EXTTEXTOUT: a rectangle, the dx array before the string, none, a count short of the string's characters
  assert.deepEqual(await linesOf('emf-text-layout'), ['clipped', 'dx first', 'no dx', 'abc', 'narrow']);
});

test("a record past its size or the file's end refuses the file; a record header cut short ends it", async () => {
  await refuses('wmf-textout-past-its-size');
  await refuses('wmf-record-past-the-file');
  assert.deepEqual(await linesOf('wmf-record-header-cut'), ['before']);
  await refuses('emf-select-past-its-size');
  await refuses('emf-font-past-its-size');
  await refuses('emf-record-past-the-file');
  assert.deepEqual(await linesOf('emf-record-header-cut'), ['before']);
  await refuses('wmf-unknown-type');
  await refuses('emf-unknown-type');
});

test('EMR_EOF and META_EOF end the file: a text record and an unknown type after them are never read', async () => {
  assert.deepEqual(await linesOf('emf-eof-ends'), ['before']);
  assert.deepEqual(await linesOf('wmf-eof-ends'), ['before']);
  assert.deepEqual(await linesOf('emf-no-eof'), ['before']);
});

test("D13's difference: a record of another kind POI refuses inside is read past here, so the text after it is read", async () => {
  assert.deepEqual(await linesOf('wmf-dib-brush-style-67'), ['after the brush']);
  assert.deepEqual(await linesOf('emf-polyline-past-its-size'), ['after the polyline']);
});

test("an unpaired surrogate in a W record is read as Java's UTF-16LE decoder reads it, with the unit after it (D11's decoder, not TextDecoder)", async () => {
  // one U+FFFD for a high surrogate and the unit after it (the B lost), one for a lone low surrogate, one for a high one at the end
  assert.deepEqual(await linesOf('emf-utf16-unpaired-surrogates'), ['A\ufffd\ufffdC\ufffd']);
});

test("the suite's cases 72 to 74: extraction-probe-inspect.docx's three metafiles read as the table's excerpts", async () => {
  const phase0 = join(here, 'text-extraction', 'suite', 'phase0');
  const zip = unzipSync(new Uint8Array(readFileSync(join(phase0, 'extraction-probe-inspect.docx'))));
  const rows = table(join(phase0, 'expected-inspection.tsv'))
    .filter((r) => r.fixture === 'extraction-probe-inspect.docx' && r.kind === 'image.metafile_text');
  assert.deepEqual(rows.map((r) => r.case).sort(), ['72', '73', '74']);
  /** docx4j 17.3.6's answers for the three, by the harness (1 December 2026); image74.emf is SimpleEMF_windows.emf. */
  const DOCX4J = {
    '/word/media/image72.wmf': ['WMF72_TEXTOUT', 'WMF72_SJIS 年度①', 'WMF72_SLOT_REUSED'],
    '/word/media/image73.emf': ['EMF73_UTF16 ünï', 'EMF73_ANSI é', 'EMF73_STOCK_FONT'],
    '/word/media/image74.emf': answers.metafiles.find((e) => e.path.endsWith('/SimpleEMF_windows.emf')).lines,
  };
  for (const row of rows) {
    const { lines, refused } = await read(zip[row.part.slice(1)]);
    assert.equal(refused, undefined, row.part);
    assert.deepEqual(lines, DOCX4J[row.part], row.part);
    const excerpt = lines.join('\n');
    assert.equal([...excerpt].length, Number(row.excerpt_length), row.part);
    assert.equal(row.summary, `pictures=1 texts=${lines.length}`, row.part);
    if (!row.selector.startsWith('/')) assert.ok(excerpt.includes(row.selector), row.part);
  }
});
