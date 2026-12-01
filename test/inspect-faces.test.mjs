// CR-036 phase 3 (sections 2.6.1, 2.6.2 and 2.6.5, D4, D12): an embedded face read and tested as docx4j reads and tests it.
// InspectFace's port held to docx4j's own readings of the suite's 11 probe faces and the fixture's 10 embedded faces,
// field by field (test/inspect-faces/docx4j-faces.json, test/java's FaceHarness, docx4j 17.3.6, whose InspectFace is
// 9296d18b0's); docx4j's font findings of the fixture held to ours, summaries included; docx4j's InspectTest and
// InspectCountsTest where they read a face; the de-obfuscation, the refusals and the budgets; and the glyph names'
// rule (xmlgraphics-commons' Glyphs, then docx4j's own). CR-036 section 5.6: docx4j CR-050 phase 7's four changes to
// D18 (d0566e30b, 13d12be39), its InspectTest's four tests mirrored.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync } from 'fflate';
import { WordprocessingMLPackage, Inspect, InspectFinding, BinaryPart, FontTablePart, Namespaces } from '../dist/index.mjs';
import { InspectFace, NotTrueType, OverBudget, FaceUnreadable, deobfuscate } from '../dist/model/text/InspectFace.mjs';
import { named, category, base, script, lowerOf, sameLetter, blankByDesign, oddAdvance } from '../dist/model/text/InspectGlyphs.mjs';
import { slot } from '../dist/model/text/InspectWalk.mjs';
import { GLYPH_LIST_SOURCE } from '../dist/model/text/glyphNames.generated.mjs';
import { UNICODE_LETTERS_VERSION } from '../dist/model/text/unicodeLetters.generated.mjs';
import { bytesEqual } from './helpers.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const suite = join(here, 'text-extraction', 'suite');
const FIXTURE = 'extraction-probe-inspect.docx';
const DOCX4J = JSON.parse(readFileSync(join(here, 'inspect-faces', 'docx4j-faces.json'), 'utf8'));

/** A face's bytes as the harness read them: a probe as it is, an embedded face de-obfuscated by its w:fontKey. */
function faceBytes(name) {
  const bang = name.indexOf('!');
  if (bang < 0) return new Uint8Array(readFileSync(join(suite, name)));
  const zip = unzipSync(new Uint8Array(readFileSync(join(suite, name.substring(0, bang)))));
  const part = name.substring(bang + 1);
  const table = new TextDecoder().decode(zip['word/fontTable.xml']);
  const rels = new TextDecoder().decode(zip['word/_rels/fontTable.xml.rels']);
  const id = [...rels.matchAll(/<Relationship [^>]*>/g)].map((m) => m[0])
    .find((r) => r.includes(`Target="${part.replace('/word/', '')}"`)).match(/Id="([^"]+)"/)[1];
  const embed = table.match(new RegExp(`<w:embed\\w+ [^>]*r:id="${id}"[^>]*>`))[0];
  const key = embed.match(/w:fontKey="([^"]*)"/)?.[1];
  return deobfuscate(zip[part.substring(1)], key);
}

/** What this package reads of a face, in the harness's shape. */
function reading(name, data) {
  const out = { face: name };
  let f;
  try {
    f = InspectFace.read(data);
  } catch (e) {
    out.refused = e instanceof NotTrueType ? 'NotTrueType' : 'unreadable';
    return out;
  }
  out.unitsPerEm = f.unitsPerEm;
  out.glyphs = f.glyphCount;
  out.held = f.held;
  try {
    InspectFace.read(data, f.held - 1);
    out.lessAllowance = 'read';
  } catch (e) {
    if (!(e instanceof OverBudget)) throw e;
    out.lessAllowance = 'OverBudget';
  }
  out.cmap = [...f.mappedCodePoints()].map((c) => [c, f.glyph(c)]);
  out.codes = [];
  let outlines = '';
  out.advances = [];
  const names = [];
  out.named = [];
  for (let g = 0; g < f.glyphCount; g++) {
    const cs = f.codes(g);
    if (cs.length > 0) out.codes.push([g, cs]);
    outlines += f.outline(g) ? '1' : '0';
    out.advances.push(f.advance(g));
    if (f.hasNames()) {
      names.push(f.name(g));
      const n = named(f.name(g));
      if (n.length > 0) out.named.push([g, n]);
    }
  }
  out.outlines = outlines;
  out.names = f.hasNames() ? names : null;
  out.features = f.featureTags();
  out.substitutions = {};
  const sets = out.features.map((t) => [t]);
  if (out.features.length > 1) sets.push(out.features);
  for (const set of sets) {
    const l = [];
    for (let g = 0; g < f.glyphCount; g++) {
      const s = f.substitutions(g, new Set(set));
      if (s.length > 0) l.push([g, [...s]]);
    }
    out.substitutions[set.join(' ')] = l;
  }
  return out;
}

test('CR-036 phase 3: each face the suite holds is read as docx4j reads it, field by field (FaceHarness, docx4j 17.3.6)', () => {
  assert.equal(DOCX4J.faces.length, 21, 'the 11 probe faces and the fixture\'s 10');
  for (const expected of DOCX4J.faces) {
    const actual = reading(expected.face, faceBytes(expected.face));
    // the harness writes its keys in this order; a field it doesn't write is undefined here too
    const shaped = Object.fromEntries(Object.keys(expected).map((k) => [k, actual[k]]));
    assert.deepEqual(shaped, expected, expected.face);
  }
});

test('CR-036 phase 3: the fixture\'s font findings are docx4j\'s, in order, summaries and subjects included', async () => {
  const pkg = await WordprocessingMLPackage.load(readFileSync(join(suite, 'phase0', FIXTURE)));
  const before = await pkg.save();
  const i = await Inspect.of(pkg);
  const ours = i.findings.filter((f) => f.kind.startsWith('font.')).map((f) => ({
    kind: f.kind, part: f.location.part, path: f.location.path, start: f.location.start ?? null, end: f.location.end ?? null,
    excerpt: f.excerpt, subject: f.subject ?? null, summary: f.summary,
  }));
  assert.deepEqual(ours, DOCX4J.inspection.findings);
  assert.deepEqual(i.skipped.map(String), DOCX4J.inspection.skipped);
  // the font parts keep their own bytes: the faces were de-obfuscated in a copy
  const after = await pkg.save();
  const x = unzipSync(before), y = unzipSync(after);
  for (const name of Object.keys(x).filter((n) => n.endsWith('.odttf'))) assert.ok(bytesEqual(x[name], y[name]), name);
});

// --- docx4j's InspectTest and InspectCountsTest, where they read a face --------------------------------

const probe = () => new Uint8Array(readFileSync(join(suite, 'support', 'inspect-fonts', 'inspect-probe-plain.ttf')));

/** The `cmap` entry of a face's directory. */
function cmapRecord(font) {
  const v = new DataView(font.buffer, font.byteOffset, font.byteLength);
  for (let t = 0, n = v.getUint16(4); t < n; t++) {
    if (String.fromCharCode(...font.subarray(12 + 16 * t, 16 + 16 * t)) === 'cmap') return 12 + 16 * t;
  }
  throw new Error('no cmap');
}

/** A face with its `cmap` replaced (InspectTest's and InspectCountsTest's builders). */
function withCmap(font, cmap) {
  const dir = cmapRecord(font);
  const out = new Uint8Array(font.length + cmap.length);
  out.set(font);
  out.set(cmap, font.length);
  const v = new DataView(out.buffer);
  v.setInt32(dir + 8, font.length);
  v.setInt32(dir + 12, cmap.length);
  return out;
}

/** InspectCountsTest.wideFace: one format 12 subtable mapping the first `codes` code points, six at a time, to glyphs `start` on. */
function wideFace(codes, start = 1) {
  const groups = Math.floor((codes + 5) / 6), sub = 16 + 12 * groups;
  const cmap = new Uint8Array(4 + 8 + sub);
  const v = new DataView(cmap.buffer);
  v.setUint16(0, 0); v.setUint16(2, 1); v.setUint16(4, 3); v.setUint16(6, 10); v.setInt32(8, 12);
  v.setUint16(12, 12); v.setUint16(14, 0); v.setInt32(16, sub); v.setInt32(20, 0); v.setInt32(24, groups);
  for (let g = 0; g < groups; g++) {
    v.setInt32(28 + 12 * g, 6 * g);
    v.setInt32(32 + 12 * g, Math.min(6 * g + 5, codes - 1));
    v.setInt32(36 + 12 * g, start | 0);
  }
  return withCmap(probe(), cmap);
}

test('CR-036 phase 3: a hostile cmap costs one face\'s budget (docx4j InspectTest.aHostileCmapCostsOneFacesBudget)', () => {
  const records = 65535, sub = 28;
  const cmap = new Uint8Array(4 + 8 * records + sub * records);
  const v = new DataView(cmap.buffer);
  v.setUint16(0, 0); v.setUint16(2, records);
  for (let r = 0; r < records; r++) {
    v.setUint16(4 + 8 * r, 3); v.setUint16(6 + 8 * r, 10); v.setInt32(8 + 8 * r, 4 + 8 * records + sub * r);
  }
  for (let r = 0; r < records; r++) {
    const at = 4 + 8 * records + sub * r;
    v.setUint16(at, 12); v.setUint16(at + 2, 0); v.setInt32(at + 4, sub); v.setInt32(at + 8, 0); v.setInt32(at + 12, 1);
    v.setInt32(at + 16, 0); v.setInt32(at + 20, 0x10ffff); v.setInt32(at + 24, 1);
  }
  const face = InspectFace.read(withCmap(probe(), cmap));
  assert.equal(face.glyph(0), 1);
  assert.equal(face.glyph(1), 2);
});

test('CR-036 phase 3: a face holds its map compactly (docx4j InspectCountsTest.aFaceHoldsItsMapCompactly)', () => {
  const plain = InspectFace.read(probe());
  assert.ok(plain.held >= 10 * 6 + 5 * 7 && plain.held < 2000, `held ${plain.held}`);
  const wide = InspectFace.read(wideFace(0x40000));
  assert.ok(wide.held >= 10 * 0x40000 && wide.held < 10 * 0x40000 + 2000, `held ${wide.held}`);
  assert.equal(wide.glyph(0), 1);
  assert.equal(wide.glyph(0x3ffff), 1 + (0x3ffff % 6));
  assert.equal(wide.glyph(0x40000), undefined);
  const codes = wide.codes(3);
  assert.equal(codes[0], 2);
  assert.equal(codes[1], 8);
  assert.throws(() => InspectFace.read(wideFace(0x40000), 10 * 0x40000), OverBudget);
  // a start glyph of 0xFFFFFFFE is past the face's glyphs, not glyph 65534 (docx4j-43's review): read signed, as Java does
  const past = InspectFace.read(wideFace(6, 0xfffffffe));
  assert.equal(past.glyph(0), undefined);
  assert.equal(past.glyph(1), undefined);
  assert.equal(past.glyph(2), undefined);
  assert.equal(past.glyph(3), 1);
});

/** A package whose font table embeds these faces, each as a font of its own, unobfuscated, and a run of text. */
async function withFaces(faces, keyed) {
  const pkg = await WordprocessingMLPackage.createPackage();
  const main = pkg.getMainDocumentPart();
  const table = new FontTablePart('/word/fontTable.xml');
  main.addTargetPart(table);
  let fonts = '<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';
  faces.forEach((data, n) => {
    const face = new BinaryPart(`/word/fonts/font${n}.ttf`, 'application/x-font-ttf', Namespaces.FONT);
    face.setBytes(data);
    const id = table.addTargetPart(face).id;
    const key = keyed?.[n] === undefined ? '' : ` w:fontKey="${keyed[n]}"`;
    fonts += `<w:font w:name="Face ${n}"><w:embedRegular r:id="${id}"${key}/></w:font>`;
  });
  table.setBytes(new TextEncoder().encode(`${fonts}</w:fonts>`));
  main.setBytes(new TextEncoder().encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document '
    + 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Face 0" w:hAnsi="Face 0"/>'
    + '</w:rPr><w:t>BODY</w:t></w:r></w:p><w:sectPr/></w:body></w:document>'));
  return pkg;
}

test('CR-036 phase 3: many wide faces reach the total, and the inspection stops (docx4j InspectCountsTest.manyWideFacesReachTheTotal, its inspection half)', async () => {
  const wide = wideFace(0x40000);
  const faces = 40;
  assert.ok(faces * wide.length < Inspect.MAX_TOTAL_BYTES, 'the faces\' bytes are within the total');
  const i = await Inspect.of(await withFaces(Array.from({ length: faces }, () => wide)));
  assert.equal(i.status, 'PARTIAL');
  assert.ok(i.skipped.some((e) => e.reason === 'limit.total_bytes'), i.skipped.join('; '));
});

test('CR-036 phase 3: a face is de-obfuscated in a copy, refused for a bad key, and skipped by what it is', async () => {
  const plain = probe();
  // Word's obfuscation: the first 32 bytes XORed with the key's bytes reversed
  const key = '{01234567-89AB-CDEF-0123-456789ABCDEF}';
  const hex = '0123456789ABCDEF0123456789ABCDEF';
  const k = Array.from({ length: 16 }, (_, j) => Number.parseInt(hex.substring(2 * j, 2 * j + 2), 16));
  const obfuscated = plain.slice();
  for (let j = 0; j < 32; j++) obfuscated[j] ^= k[15 - (j % 16)];
  assert.ok(bytesEqual(deobfuscate(obfuscated, key), plain));
  assert.ok(bytesEqual(deobfuscate(plain, undefined), plain));
  assert.ok(bytesEqual(deobfuscate(plain, ''), plain));
  assert.equal(deobfuscate(obfuscated, '{0123}'), undefined, 'not 32 hex digits');
  assert.equal(deobfuscate(obfuscated.subarray(0, 31), key), undefined, 'under 32 bytes');
  const copy = obfuscated.slice();
  deobfuscate(obfuscated, key);
  assert.ok(bytesEqual(obfuscated, copy), 'the bytes given are left as they are');

  // through the walk: a face read; a bad key unreadable; CFF and a collection not decoded; a truncated face unreadable
  const otto = plain.slice(); otto.set([0x4f, 0x54, 0x54, 0x4f], 0);
  const ttcf = plain.slice(); ttcf.set([0x74, 0x74, 0x63, 0x66], 0);
  const i = await Inspect.of(await withFaces([obfuscated, plain, otto, ttcf, plain.subarray(0, 40), new Uint8Array(8)], [key, '{bad}']));
  assert.deepEqual(i.skipped.map(String), [
    'unreadable@|/word/fonts/font1.ttf|', 'not_decoded@|/word/fonts/font2.ttf|', 'not_decoded@|/word/fonts/font3.ttf|',
    'unreadable@|/word/fonts/font4.ttf|', 'unreadable@|/word/fonts/font5.ttf|']);
  const embedded = i.findings.filter((f) => f.kind === InspectFinding.FONT_EMBEDDED);
  assert.deepEqual(embedded.map((f) => [f.location.part, f.subject, f.summary]), [['/word/fonts/font0.ttf', 'Face 0', 'Face 0: 4 characters']]);

  // the reader's refusals, by class
  assert.throws(() => InspectFace.read(otto), NotTrueType);
  assert.throws(() => InspectFace.read(ttcf), NotTrueType);
  assert.throws(() => InspectFace.read(plain.subarray(0, 40)), FaceUnreadable);
  assert.throws(() => InspectFace.read(new Uint8Array(2)), FaceUnreadable);
  const notTrue = plain.slice(); notTrue.set([0, 0, 0, 9], 0);
  assert.throws(() => InspectFace.read(notTrue), (e) => e instanceof FaceUnreadable && e.message === 'not a TrueType font');
});

test('CR-036 phase 3: a glyph name names a character as xmlgraphics-commons\' Glyphs and docx4j read it (docx4j\'s own named(), FaceHarness)', () => {
  assert.match(GLYPH_LIST_SOURCE, /^adobe-type-tools\/agl-aglfn 4036a9ca80a62f64f9de4f7321a9a045ad0ecfd6$/);
  // the lists' names (a Zapf Dingbats name in the same map, an AGL name of several characters naming none), uni and u
  // values with Java's parseInt (a sign allowed, a surrogate a unit), docx4j's own u with five or six capitals, ligatures
  assert.equal(DOCX4J.named.length, 50);
  for (const [name, expected] of DOCX4J.named) assert.deepEqual(named(name), expected, name);
  assert.deepEqual(named(undefined), []);
});

test('CR-036 phase 3: the face tests read Unicode 15.0 as docx4j\'s JDK 21 does, not the runtime\'s Unicode (D12)', () => {
  assert.equal(UNICODE_LETTERS_VERSION, '15.0.0');
  assert.equal(category(0x41), 'Lu');
  assert.equal(category(0x2c), 'P');
  assert.equal(category(0x24), 'P', 'a symbol is P');
  assert.equal(category(0x4e00), 'Lo');
  assert.equal(category(0xe000), 'Co');
  assert.equal(category(0xd800), 'Cs');
  // U+1C89 CYRILLIC CAPITAL LETTER TJE is Unicode 16.0's: unassigned at 15.0, so never tested
  assert.equal(category(0x1c89), 'Cn');
  assert.equal(script(0x41), 'LATIN');
  assert.equal(script(0x391), 'GREEK');
  assert.equal(script(0x4e00), 'CJK');
  assert.equal(script(0xac00), 'HANGUL');
  assert.equal(script(0x30), 'DIGIT');
  assert.equal(script(0x2c), '', 'not a letter or digit');
  assert.equal(lowerOf(0x130), 0x69);
  assert.equal(lowerOf(0x1e9e), 0xdf);
  assert.equal(base(0x131), 'i', 'dotless i folds to i');
  assert.equal(base(0xe9), 'e', 'its mark dropped');
  assert.equal(base(0xfb01), 'fi', 'a ligature decomposed');
  assert.equal(base(0x2b9), '', 'a modifier letter dropped');
  assert.equal(base(0x2b0), 'h', 'a superscript letter decomposed');
});

// --- CR-036 section 5.6: docx4j CR-050 phase 7 (d0566e30b, 13d12be39), its InspectTest's tests mirrored -------------

test('CR-036 s5.6: a Persian face shares Arabic letters by design (docx4j InspectTest.persianFacesShareArabicLettersByDesign)', () => {
  const same = [[0x064a, 0x06cc], [0x0643, 0x06a9], [0x0629, 0x06c0], [0x0131, 0x69], [0x0111, 0x64]];
  for (const [c, d] of same) {
    assert.ok(sameLetter(c, d), `${c.toString(16)} ${d.toString(16)}`);
    assert.ok(sameLetter(d, c), `${d.toString(16)} ${c.toString(16)}`);
  }
  const distinct = [[0x0628, 0x062a], [0x06cc, 0x0628], [0x06a9, 0x06af], [0x0629, 0x0647], [0x69, 0x6c]];
  for (const [c, d] of distinct) assert.ok(!sameLetter(c, d), `${c.toString(16)} ${d.toString(16)}`);
  assert.equal(base(0x064a), '\u06cc');
  assert.equal(base(0x0629), '\u06d5');
  assert.equal(base(0x06c0), '\u06d5', 'heh with yeh above: its hamza a mark');
});

test('CR-036 s5.6: East Asian text is tested in the eastAsia face (docx4j InspectTest.eastAsianTextIsTestedInTheEastAsiaFace)', () => {
  assert.equal(slot(0x534a, false, undefined, undefined), 'eastAsia'); // 半
  assert.equal(slot(0x3001, false, undefined, 'zh-CN'), 'eastAsia'); // ideographic comma
  assert.equal(slot(0xff05, false, undefined, undefined), 'eastAsia'); // fullwidth percent
  assert.equal(slot(0x2f, false, 'eastAsia', 'zh-CN'), 'ascii');
  assert.equal(slot(0xd7, false, undefined, undefined), 'hAnsi');
  assert.equal(slot(0xd7, false, 'eastAsia', undefined), 'eastAsia');
  assert.equal(slot(0xe9, false, 'eastAsia', 'ja-JP'), 'hAnsi');
  assert.equal(slot(0xe9, false, 'eastAsia', 'zh-CN'), 'eastAsia');
  assert.equal(slot(0x062a, false, undefined, undefined), 'cs');
  assert.equal(slot(0x534a, true, undefined, undefined), 'cs');
  assert.equal(slot(0xe6, false, undefined, undefined), 'hAnsi');
});

test('CR-036 s5.6: a symbol face\'s space is no blank (docx4j InspectTest.aSymbolFacesSpaceIsNoBlank)', () => {
  assert.ok(blankByDesign(0xf020));
  assert.ok(blankByDesign(0x20));
  assert.ok(blankByDesign(0x200b));
  assert.ok(!blankByDesign(0xf0a0), 'Wingdings and Webdings draw U+F0A0');
  assert.ok(!blankByDesign(0xf041));
  assert.ok(!blankByDesign(0x41));
  assert.ok(!blankByDesign(0x534a));
});

test('CR-036 s5.6: an Arabic letter\'s width is not tested (docx4j InspectTest.anArabicLettersWidthIsNotTested)', () => {
  assert.ok(!oddAdvance(0x062a, 3542, 2048), "CTraditional Arabic's teh");
  assert.ok(!oddAdvance(0x0644, 3244, 2048));
  assert.ok(oddAdvance(0x062a, 0, 2048), 'a zero advance still is');
  assert.ok(oddAdvance(0x70, 5831, 2048), "a calculator key face's p, as found");
  assert.ok(oddAdvance(0x43, 4669, 2048));
  assert.ok(!oddAdvance(0x43, 1400, 2048));
  assert.ok(!oddAdvance(0x01c5, 3500, 2048), 'titlecase Dž');
});
