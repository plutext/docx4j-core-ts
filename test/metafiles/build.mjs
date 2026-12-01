// CR-036 phase 3: metafiles built in memory for test/metafiles.test.mjs, each a WMF or EMF of a few records around the
// rule it probes (the object table, a SYMBOL font, ETO_GLYPH_INDEX, the line rule, META_EXTTEXTOUT's rectangle and pad
// byte, a record past its size, the end records, D13's differences). docx4j-built-answers.json is what docx4j's
// InspectImages.metafileText answers for these exact bytes; the test holds the SHA-1 of each to it.
//
// Run as a script with a directory, it writes each case there as <name>.wmf or <name>.emf, for the harness
// (test/java/README.md, "The metafile harness"); with no directory it writes nothing.
//
//   node test/metafiles/build.mjs <directory>
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const le16 = (n) => [n & 0xff, (n >>> 8) & 0xff];
const le32 = (n) => [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff];
/** A string's bytes, one a character (its code point's low byte), or an array of bytes as given. */
const bytes = (s) => (typeof s === 'string' ? [...s].map((c) => c.charCodeAt(0) & 0xff) : [...s]);
const utf16 = (s) => [...s].flatMap((c) => { const u = c.charCodeAt(0); return [u & 0xff, u >>> 8]; });
const padTo = (a, n) => { const b = [...a]; while (b.length % n) b.push(0); return b; };

// --- WMF ------------------------------------------------------------------------------------------------------------

/** A WMF record: its size in words (`words` overrides it), its function, its parameters padded to a word. */
export const wmfRecord = (fn, params, words) => {
  const p = padTo(params, 2);
  return [...le32(words ?? (6 + p.length) / 2), ...le16(fn), ...p];
};

/** A WMF: the placeable header (unless `placeable` is false), the standard header, the records, META_EOF unless `eof` is false. */
export function wmf(records, { placeable = true, eof = true } = {}) {
  const body = records.flat();
  const end = eof ? wmfRecord(0x0000, []) : [];
  const header = [...le16(1), ...le16(9), ...le16(0x0300), ...le32((18 + body.length + end.length) / 2), ...le16(8),
    ...le32(64), ...le16(0)];
  const key = placeable
    ? [0xd7, 0xcd, 0xc6, 0x9a, ...le16(0), ...le16(0), ...le16(0), ...le16(1000), ...le16(1000), ...le16(1440), ...le32(0),
      ...le16(0)]
    : [];
  return new Uint8Array([...key, ...header, ...body, ...end]);
}

/** META_CREATEFONTINDIRECT: a LOGFONT of the character set, its face name NUL-ended. */
export const wmfFont = (charset, face = 'Arial') => wmfRecord(0x02fb,
  [...le16(-12), ...le16(0), ...le16(0), ...le16(0), ...le16(400), 0, 0, 0, charset, 0, 0, 0, 0, ...bytes(face), 0]);
/** META_CREATEPENINDIRECT. */
export const wmfPen = () => wmfRecord(0x02fa, [...le16(0), ...le16(1), ...le16(0), ...le32(0)]);
/** META_CREATEBRUSHINDIRECT. */
export const wmfBrush = () => wmfRecord(0x02fc, [...le16(0), ...le32(0), ...le16(0)]);
export const wmfSelect = (i) => wmfRecord(0x012d, le16(i));
export const wmfDelete = (i) => wmfRecord(0x01f0, le16(i));
/** META_TEXTOUT: the string's bytes padded to a word, its count `length` (the bytes' by default). */
export const textOut = (s, length) => {
  const b = bytes(s);
  return wmfRecord(0x0521, [...le16(length ?? b.length), ...padTo(b, 2), ...le16(100), ...le16(200)]);
};
/**
 * META_EXTTEXTOUT: the options, the rectangle where `rect`, the string with `pad` as its pad byte where its length is
 * odd, a dx array where `dx`.
 */
export const extTextOut = (s, { options = 0, rect = false, pad = 0, dx = false } = {}) => {
  const b = bytes(s);
  return wmfRecord(0x0a32, [...le16(100), ...le16(200), ...le16(b.length), ...le16(options),
    ...(rect ? [...le16(0), ...le16(0), ...le16(500), ...le16(500)] : []), ...(b.length % 2 ? [...b, pad] : b),
    ...(dx ? b.flatMap(() => le16(50)) : [])]);
};

// --- EMF ------------------------------------------------------------------------------------------------------------

/** An EMF record: its type, its size (`size` overrides it), its parameters padded to a dword. */
export const emfRecord = (type, params, size) => {
  const p = padTo(params, 4);
  return [...le32(type), ...le32(size ?? 8 + p.length), ...p];
};

/** An EMF: EMR_HEADER (88 bytes, no description), the records, EMR_EOF unless `eof` is false, then `after`'s bytes. */
export function emf(records, { eof = true, after = [] } = {}) {
  const body = records.flat();
  const end = eof ? emfRecord(14, [...le32(0), ...le32(16), ...le32(20)]) : [];
  const header = emfRecord(1, [
    ...le32(0), ...le32(0), ...le32(100), ...le32(100), // Bounds
    ...le32(0), ...le32(0), ...le32(2540), ...le32(2540), // Frame
    ...le32(0x464d4520), ...le32(0x10000), ...le32(88 + body.length + end.length), ...le32(records.length + 2),
    ...le16(8), ...le16(0), // Handles, Reserved
    ...le32(0), ...le32(0), ...le32(0), // nDescription, offDescription, nPalEntries
    ...le32(1920), ...le32(1080), ...le32(508), ...le32(286), // Device, Millimeters
  ]);
  return new Uint8Array([...header, ...body, ...end, ...after]);
}

/** EMR_EXTCREATEFONTINDIRECTW: a bare LOGFONT (92 bytes) of the character set, in the slot given. */
export const emfFont = (slot, charset, face = 'Arial') => emfRecord(0x52, [...le32(slot), ...le32(-12), ...le32(0),
  ...le32(0), ...le32(0), ...le32(400), 0, 0, 0, charset, 0, 0, 0, 0, ...padTo(utf16(face), 64).slice(0, 64)]);
export const emfSelect = (i) => emfRecord(0x25, le32(i));
export const emfDelete = (i) => emfRecord(0x28, le32(i));
/** EMR_CREATEPEN in the slot given. */
export const emfPen = (slot) => emfRecord(0x26, [...le32(slot), ...le32(0), ...le32(1), ...le32(0), ...le32(0)]);

/**
 * EMR_EXTTEXTOUTW (EMR_EXTTEXTOUTA where `wide` is false): the fields, the rectangle where the options name one, then
 * the string and a dx array of a value a character, the dx array first where `dxFirst`, none where `dx` is false;
 * `chars` is the record's count (the string's by default).
 */
export const emfText = (s, { wide = true, options = 0, chars, dx = true, dxFirst = false } = {}) => {
  const b = wide ? utf16(s) : bytes(s);
  const n = chars ?? (wide ? b.length / 2 : b.length);
  const fields = 8 + 16 + 4 + 8 + 8 + 4 + 4 + 4 + ((options & 0x6) !== 0 ? 16 : 0) + 4;
  const str = padTo(b, 4);
  const dxs = dx ? Array.from({ length: n }, () => le32(50)).flat() : [];
  const offString = dxFirst ? fields + dxs.length : fields;
  const offDx = !dx ? 0 : dxFirst ? fields : fields + str.length;
  return emfRecord(wide ? 0x54 : 0x53, [
    ...le32(0), ...le32(0), ...le32(-1), ...le32(-1), // Bounds
    ...le32(1), // iGraphicsMode: GM_COMPATIBLE
    ...le32(0x3f800000), ...le32(0x3f800000), // exScale, eyScale: 1.0
    ...le32(100), ...le32(200), // Reference
    ...le32(n), ...le32(offString), ...le32(options),
    ...((options & 0x6) !== 0 ? [...le32(0), ...le32(0), ...le32(500), ...le32(500)] : []),
    ...le32(offDx), ...(dxFirst ? [...dxs, ...str] : [...str, ...dxs]),
  ]);
};

// --- the cases ------------------------------------------------------------------------------------------------------

const ANSI = 0, SYMBOL = 2, SHIFTJIS = 128, GREEK = 161;
/** Αβγ in windows-1253, Áâã in windows-1252: which code page a record was decoded in. */
const GREEK_BYTES = [0xc1, 0xe2, 0xe3];
const narrow = (s) => emfText(s, { wide: false });

/** Each case's bytes, by name. */
export const CASES = {
  // the object table: a WMF object takes the lowest free slot; an EMF font the slot its record names; a stock font is ANSI
  'wmf-lowest-free-slot': wmf([wmfPen(), wmfFont(ANSI), wmfDelete(0), wmfFont(GREEK), wmfSelect(0), textOut(GREEK_BYTES)]),
  'wmf-deleted-slot': wmf([wmfFont(GREEK), wmfSelect(0), wmfDelete(0), wmfFont(ANSI), wmfDelete(0), wmfSelect(0),
    textOut(GREEK_BYTES)]),
  'wmf-other-object-selected': wmf([wmfFont(GREEK), wmfPen(), wmfSelect(0), wmfSelect(1), textOut(GREEK_BYTES), wmfBrush(),
    wmfSelect(2), extTextOut(GREEK_BYTES)]),
  'emf-font-slots': emf([emfFont(5, GREEK), emfFont(2, ANSI), emfSelect(5), narrow(GREEK_BYTES), emfSelect(2),
    narrow(GREEK_BYTES), emfSelect(5), emfDelete(5), emfSelect(5), narrow(GREEK_BYTES)]),
  'emf-stock-font': emf([emfFont(1, GREEK), emfSelect(1), narrow(GREEK_BYTES), emfSelect(0x8000000d), narrow(GREEK_BYTES),
    emfSelect(1), emfSelect(0x80000000), narrow(GREEK_BYTES), emfSelect(0x80000011), narrow(GREEK_BYTES)]),
  'emf-pen-in-a-font-slot': emf([emfFont(3, GREEK), emfPen(3), emfSelect(3), narrow(GREEK_BYTES)]),
  // a SYMBOL font: an 8-bit record left out, EMR_EXTTEXTOUTW kept (CR-036 section 2.6.3, decided (a))
  'wmf-symbol': wmf([wmfFont(SYMBOL, 'Symbol'), wmfSelect(0), textOut('abc'), extTextOut('def'), wmfFont(ANSI), wmfSelect(1),
    textOut('ghi')]),
  'emf-symbol': emf([emfFont(1, SYMBOL, 'Symbol'), emfSelect(1), narrow('abc'), emfText('W kept')]),
  // ETO_GLYPH_INDEX
  'wmf-glyph-index': wmf([extTextOut('glyphs', { options: 0x10 }), extTextOut('chars')]),
  'emf-glyph-index': emf([emfText('wide glyphs', { options: 0x10 }), emfText('narrow glyphs', { wide: false, options: 0x10 }),
    emfText('wide chars')]),
  // the line rule: trailing NULs dropped; a line of white space only (Java's Character.isWhitespace) left out
  'wmf-trailing-nuls': wmf([textOut([0x41, 0x42, 0, 0]), textOut([0x41, 0, 0x42]), textOut([0, 0]), extTextOut([0x43, 0x44, 0])]),
  'emf-trailing-nuls': emf([emfText('EF\u0000\u0000'), emfText('\u0000'), emfText('G\u0000H')]),
  'wmf-white-space': wmf([textOut(' \t'), textOut([0xa0]), textOut([0x1c]), textOut([0x20, 0x41])]),
  'emf-white-space': emf([emfText('　 '), emfText(' '), emfText(' '), emfText('\u0085'), emfText('  '),
    emfText('᠎')]),
  // META_EXTTEXTOUT's rectangle (read where the options name one and the record has room) and pad byte (decoded, then the
  // text cut to the count in characters)
  'wmf-ext-rectangle': wmf([extTextOut('clipped', { options: 0x4, rect: true }), extTextOut('opaque', { options: 0x2, rect: true, dx: true })]),
  'wmf-ext-rectangle-no-room': wmf([extTextOut('abc', { options: 0x2 })]),
  'wmf-ext-rectangle-room-by-size': wmf([extTextOut('abcdefgh', { options: 0x2 })]),
  'wmf-ext-pad-byte': wmf([extTextOut('abc', { pad: 0x58 }), textOut([0x61, 0x62, 0x63, 0x58], 3), extTextOut('abc')]),
  'wmf-ext-pad-byte-dbcs': wmf([wmfFont(SHIFTJIS, 'MS Gothic'), wmfSelect(0), extTextOut([0x82, 0xa0, 0x41], { pad: 0x5a }),
    textOut([0x82, 0xa0, 0x41, 0x5a], 3)]),
  'wmf-standard-header': wmf([textOut('no placeable header')], { placeable: false }),
  // EMR_EXTTEXTOUT's string: its offsets, a rectangle, the dx array first, a count short of its bytes
  'emf-text-layout': emf([emfText('clipped', { options: 0x4 }), emfText('dx first', { dxFirst: true }),
    emfText('no dx', { dx: false }), emfText('abcdef', { chars: 3 }), narrow('narrow')]),
  // a record past its size or the file's end, and a record header cut short
  'wmf-textout-past-its-size': wmf([textOut('before'), wmfRecord(0x0521, [8, 0, ...bytes('abcdefgh'), 0, 0, 0, 0], 5)]),
  'wmf-record-past-the-file': wmf([textOut('before'), wmfRecord(0x0213, [0, 0, 0, 0], 40)], { eof: false }),
  'wmf-record-header-cut': new Uint8Array([...wmf([textOut('before')], { eof: false }), 9, 0, 0]),
  'emf-select-past-its-size': emf([emfText('before'), emfRecord(0x25, [], 8)]),
  'emf-font-past-its-size': emf([emfText('before'), emfRecord(0x52, new Array(60).fill(0))]),
  'emf-record-past-the-file': emf([emfText('before'), emfRecord(0x36, [0, 0, 0, 0, 0, 0, 0, 0], 400)], { eof: false }),
  'emf-record-header-cut': emf([emfText('before')], { eof: false, after: [0x36, 0, 0] }),
  // META_EOF and EMR_EOF end the file: what follows is never read
  'wmf-eof-ends': new Uint8Array([...wmf([textOut('before')]), ...textOut('after'), ...wmfRecord(0x0999, [])]),
  'emf-eof-ends': emf([emfText('before')], { after: [...emfText('after'), ...emfRecord(0x45, [])] }),
  'emf-no-eof': emf([emfText('before')], { eof: false }),
  // a record type POI doesn't know
  'wmf-unknown-type': wmf([textOut('before'), wmfRecord(0x0999, [0, 0])]),
  'emf-unknown-type': emf([emfText('before'), emfRecord(0x45, [])]),
  // unpaired surrogates in an EMR_EXTTEXTOUTW: Java's UTF-16LE decoder takes a high surrogate and the unit after it as one
  // malformed sequence, where TextDecoder would replace the surrogate alone (D11's decoder reads UTF-16LE as Java does)
  'emf-utf16-unpaired-surrogates': emf([emfText('A\ud800B\udc00C\ud800')]),
  // D13's difference: a record of another kind, malformed inside, which POI refuses and this reader reads past by its size
  'wmf-dib-brush-style-67': wmf([wmfRecord(0x0142, [67, 0, 0, 0]), textOut('after the brush')]),
  'emf-polyline-past-its-size': emf([emfRecord(0x57, [...le32(0), ...le32(0), ...le32(10), ...le32(10), ...le32(10), ...le16(20),
    ...le16(20), ...le16(30), ...le16(30)]), emfText('after the polyline')]),
  // each character set's code page (D11): a WMF META_TEXTOUT and an EMF EMR_EXTTEXTOUTA drawn in it, below
};

/**
 * The code pages' probe text (D11, CR-036 section 2.6.5): 'A', then every byte from 0x80 to 0xFF before each of four
 * trails (0x40, a pair's usual trail; 0x20 and 0x7F, which no lead takes; 0xFF), so that each double-byte page meets its
 * pairs of each shape, and a lead byte (0x81) at the record's end.
 */
const CODE_PAGE_PROBE = [0x41];
for (let b = 0x80; b <= 0xff; b++) CODE_PAGE_PROBE.push(b, 0x40, b, 0x20, b, 0x7f, b, 0xff);
CODE_PAGE_PROBE.push(0x81);
/** Every LOGFONT character set the WD's table names but SYMBOL, and 200, which it doesn't (windows-1252). */
const CHARSETS = [0, 1, 77, 128, 129, 130, 134, 136, 161, 162, 163, 177, 178, 186, 200, 204, 222, 238, 255];
for (const cs of CHARSETS) {
  CASES[`wmf-code-page-${cs}`] = wmf([wmfFont(cs), wmfSelect(0), textOut(CODE_PAGE_PROBE)]);
  CASES[`emf-code-page-${cs}`] = emf([emfFont(1, cs), emfSelect(1), emfText(CODE_PAGE_PROBE, { wide: false })]);
}

/** A case's file name: its name and the format `InspectImages.isWmf` reads it as. */
export const fileName = (name) => {
  const b = CASES[name];
  const placeable = b[0] === 0xd7 && b[1] === 0xcd && b[2] === 0xc6 && b[3] === 0x9a;
  const wmfHeader = (b[0] === 1 || b[0] === 2) && b[1] === 0 && b[2] === 9 && b[3] === 0;
  return name + (placeable || wmfHeader ? '.wmf' : '.emf');
};

if (process.argv[1] === fileURLToPath(import.meta.url) && process.argv[2] !== undefined) {
  mkdirSync(process.argv[2], { recursive: true });
  for (const name of Object.keys(CASES)) writeFileSync(join(process.argv[2], fileName(name)), CASES[name]);
  console.log(Object.keys(CASES).length + ' metafiles -> ' + process.argv[2]);
}
