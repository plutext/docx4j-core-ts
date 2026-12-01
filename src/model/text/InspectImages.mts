// CR-036: the text an image part draws (docx4j's InspectImages, CR-050 D21). Phase 2: an SVG's `<text>` elements, the
// part parsed as XML by this package's reader (CR-033), never fetching. Phase 3: a WMF's or EMF's text records (D5),
// read as docx4j reads them through its copy of Apache POI's HWMF and HEMF code (D13 (a)), each record's bytes decoded
// by the generated code pages (D11 (b)).
import { iter, SVG } from './InspectXml.mjs';
import { decodeCodePage } from './codePages.mjs';

/** True for a metafile's content type (WMF or EMF). */
export function isMetafile(contentType: string | undefined): boolean {
  if (contentType === undefined) return false;
  const t = contentType.toLowerCase();
  return t === 'image/x-emf' || t === 'image/x-wmf' || t === 'image/emf' || t === 'image/wmf';
}

/** True for an SVG image part's content type. */
export function isSvg(contentType: string | undefined): boolean {
  return contentType !== undefined && contentType.toLowerCase() === 'image/svg+xml';
}

/** The lines of an SVG's text, one per `<text>` element with characters, in document order. */
export function svgText(root: Element | undefined): string[] {
  const out: string[] = [];
  if (root === undefined) return out;
  for (const t of iter(root, SVG, 'text')) {
    const s = collapse(t.textContent ?? '');
    if (s !== '') out.push(s);
  }
  return out;
}

/** White space collapsed as SVG's default `xml:space` does: runs to one space, the ends dropped. */
export function collapse(s: string): string {
  let b = '';
  let space = false;
  for (let i = 0; i < s.length; i++) {
    const c = s[i]!;
    if (c === ' ' || c === '\t' || c === '\n' || c === '\r') {
      space = true;
    } else {
      if (space && b.length > 0) b += ' ';
      space = false;
      b += c;
    }
  }
  return b;
}

// --- metafiles ---------------------------------------------------------------------------------------------------------
//
// docx4j's `InspectImages.metafileText` (CR-050 phase 3) hands the bytes to its copy of Apache POI's HWMF or HEMF reader,
// which parses every record, and then reads the text, font, select and delete records the parse produced. This port
// (CR-036 D13 (a)) takes POI's framing, record by record, and POI's reading of those four kinds of record, from docx4j's
// copy at 9296d18b0 (whose parsing is 17.3.6's); every other record is skipped by its size, so a file POI refuses for a
// record of another kind, malformed inside, is read here (a listed difference, test/metafiles/). Line numbers below are
// docx4j's, under docx4j-core/src/main/java/org/docx4j/org/apache/poi/.

/** A metafile the reader refuses where POI throws: the walk skips the part as `unreadable`. */
class MetafileUnreadable extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'MetafileUnreadable';
  }
}

/** Java's `Integer.MAX_VALUE`. */
const MAX_INT = 0x7fffffff;
/** `HemfText.MAX_RECORD_LENGTH`: the longest string an EMF text record may hold. */
const EMF_TEXT_MAX = 1000000;
/** The code page of a font a table names nowhere, and of a stock font: ANSI. */
const ANSI = 'windows-1252';
/** UTF-16, a W record's encoding whatever its font. */
const UTF_16LE = 'UTF-16LE';
/** `FontCharset.SYMBOL`'s value: a font whose 8-bit records are glyph codes. */
const SYMBOL_CHARSET = 2;
/** `ETO_GLYPH_INDEX` (`HwmfText.WmfExtTextOutOptions`, line 290): the string is the font's glyph indices. */
const ETO_GLYPH_INDEX = 0x0010;
/** `ETO_OPAQUE` and `ETO_CLIPPED`: either brings an `ExtTextOut` record's rectangle. */
const ETO_OPAQUE_OR_CLIPPED = 0x0006;

/**
 * A LOGFONT character set to the Java charset docx4j decodes it with: `InspectImages.CHARSETS`, a fixed table so that
 * every implementation agrees whatever the locale (DEFAULT and OEM are windows-1252 on purpose). SYMBOL (2) is absent,
 * its records left out; a value no entry names is windows-1252, as `codePage` reads POI's `FontCharset.valueOf`.
 */
const CHARSETS: { readonly [lfCharSet: number]: string } = {
  0: 'windows-1252', 1: 'windows-1252', 255: 'windows-1252', 77: 'x-MacRoman', 128: 'windows-31j', 129: 'x-windows-949',
  130: 'x-Johab', 134: 'GBK', 136: 'x-windows-950', 161: 'windows-1253', 162: 'windows-1254', 163: 'windows-1258',
  177: 'windows-1255', 178: 'windows-1256', 186: 'windows-1257', 204: 'windows-1251', 222: 'x-windows-874',
  238: 'windows-1250',
};

/** The code page of a font's character set (`InspectImages.codePage`). */
function codePage(lfCharSet: number): string {
  return CHARSETS[lfCharSet] ?? ANSI;
}

/** MS-EMF's stock fonts (OEM_FIXED_FONT to DEFAULT_GUI_FONT), selected with the high bit set: ANSI. */
const STOCK_FONTS = [10, 11, 12, 13, 14, 16, 17];

/** `HwmfRecordType`'s ids: every WMF record POI knows, each with a reader but `eof`. */
const WMF_TYPES = new Set([
  0x0000, 0x0436, 0x0817, 0x0922, 0x0830, 0x02fc, 0x02fb, 0x00f7, 0x01f9, 0x02fa, 0x06ff, 0x01f0, 0x0940, 0x0142, 0x0b41,
  0x0418, 0x0626, 0x0415, 0x0548, 0x0a32, 0x0228, 0x0419, 0x0429, 0x0416, 0x012a, 0x0213, 0x0214, 0x0220, 0x0211, 0x020f,
  0x012b, 0x061d, 0x081a, 0x0324, 0x0325, 0x0538, 0x0035, 0x041b, 0x0139, 0x0127, 0x061c, 0x001e, 0x0412, 0x0410, 0x012c,
  0x012d, 0x0234, 0x0201, 0x0102, 0x0d33, 0x0149, 0x0103, 0x0231, 0x0037, 0x041f, 0x0106, 0x0105, 0x0104, 0x0107, 0x012e,
  0x0108, 0x0209, 0x020a, 0x020e, 0x020d, 0x020c, 0x020b, 0x0b23, 0x0f43, 0x0521,
]);
const META_EOF = 0x0000;
const META_TEXTOUT = 0x0521;
const META_EXTTEXTOUT = 0x0a32;
const META_CREATEFONTINDIRECT = 0x02fb;
const META_SELECTOBJECT = 0x012d;
const META_DELETEOBJECT = 0x01f0;
/**
 * MS-WMF's object records, each of which takes a slot of the object table (`InspectImages.WMF_OBJECT_RECORDS`):
 * CREATEBRUSHINDIRECT, CREATEFONTINDIRECT, CREATEPALETTE, CREATEPATTERNBRUSH, CREATEPENINDIRECT, CREATEREGION and
 * DIBCREATEPATTERNBRUSH.
 */
const WMF_OBJECT_RECORDS = new Set([0x02fc, META_CREATEFONTINDIRECT, 0x00f7, 0x01f9, 0x02fa, 0x06ff, 0x0142]);

/** `HemfRecordType`'s ids: 1 to 0x7A but 0x45, 0x6B and 0x75. */
function isEmfType(id: number): boolean {
  return id >= 1 && id <= 0x7a && id !== 0x45 && id !== 0x6b && id !== 0x75;
}
const EMR_HEADER = 1;
const EMR_EOF = 14;
const EMR_SELECTOBJECT = 0x25;
const EMR_DELETEOBJECT = 0x28;
const EMR_EXTCREATEFONTINDIRECTW = 0x52;
const EMR_EXTTEXTOUTA = 0x53;
const EMR_EXTTEXTOUTW = 0x54;
/** `HemfRecordIterator.HEADER_SIZE`: an EMF record's type and size. */
const EMR_HEADER_SIZE = 8;

/** The panose enumerations' sizes in `HemfFont.LogFontPanose`, in the order its record holds them. */
const PANOSE_VALUES = [6, 16, 12, 10, 10, 9, 12, 16, 14, 8];

/** Java's `(int)` of a whole number: the low 32 bits, signed. */
function int32(n: number): number {
  return n | 0;
}

/**
 * The bytes of a metafile read as POI's `LittleEndianInputStream` over a `ByteArrayInputStream` reads them: little-endian,
 * a read past the end refused (POI's "Unexpected end-of-file").
 */
class LittleEndianReader {
  pos = 0;

  constructor(private readonly d: Uint8Array) {}

  available(): number {
    return this.d.length - this.pos;
  }

  private take(n: number): number {
    if (this.d.length - this.pos < n) {
      this.pos = this.d.length;
      throw new MetafileUnreadable('Unexpected end-of-file');
    }
    const p = this.pos;
    this.pos += n;
    return p;
  }

  u8(): number {
    return this.d[this.take(1)]!;
  }

  u16(): number {
    const p = this.take(2);
    return this.d[p]! | (this.d[p + 1]! << 8);
  }

  /** `readShort`: signed. */
  i16(): number {
    return (this.u16() << 16) >> 16;
  }

  /** `readInt`: signed. */
  i32(): number {
    const p = this.take(4);
    const d = this.d;
    return d[p]! | (d[p + 1]! << 8) | (d[p + 2]! << 16) | (d[p + 3]! << 24);
  }

  /** `readUInt`: 0 to 2^32 - 1. */
  u32(): number {
    return this.i32() >>> 0;
  }

  /** `readFully` of `n` bytes, refused where fewer are left. */
  bytes(n: number): Uint8Array {
    const p = this.take(n);
    return this.d.subarray(p, p + n);
  }

  /** `LittleEndianInputStream.skipFully(int)` (and `IOUtils.skipFully` checked by its caller): all `n`, or refused. */
  skipFully(n: number): void {
    if (n === 0) return;
    if (n < 0) throw new MetafileUnreadable('Skip count must be non-negative, actual: ' + n);
    this.take(n);
  }

  /** `InputStream.skip`: as many as are left, up to `n`. */
  skip(n: number): void {
    if (n > 0) this.pos += Math.min(n, this.available());
  }
}

/** A text record's string as its reader keeps it, for `getText` when the record plays. */
interface TextRecord {
  readonly kind: 'text';
  /** The record type: META_TEXTOUT, META_EXTTEXTOUT, EMR_EXTTEXTOUTA or EMR_EXTTEXTOUTW. */
  readonly type: number;
  /** The string's bytes as read: undefined where an EMF record names no string POI reads. */
  readonly raw: Uint8Array | undefined;
  /** The record's character count, signed as POI reads it. */
  readonly length: number;
  readonly glyphIndex: boolean;
}

/** The records the text rule reads; every other record is read past. */
type MetafileRecord =
  | TextRecord
  /** An object record: a font's character set where it is one (`lfCharSet`), else undefined. */
  | { readonly kind: 'object'; readonly lfCharSet: number | undefined }
  /** An EMF font: the slot its record names. */
  | { readonly kind: 'font'; readonly slot: number; readonly lfCharSet: number }
  | { readonly kind: 'select'; readonly index: number }
  | { readonly kind: 'delete'; readonly index: number };

/** The text of `META_TEXTOUT` (`HwmfText.WmfTextOut.getText`, lines 243 to 255): exactly its length's bytes. */
async function textOutText(r: TextRecord, charset: string): Promise<string> {
  // IOUtils.safelyClone(rawTextBytes, 0, stringLength, ...): a negative length refused
  if (r.length < 0) throw new MetafileUnreadable('Invalid offset/length specified: length ' + r.length);
  const raw = r.raw!;
  return decodeCodePage(charset, raw.subarray(0, Math.min(raw.length, r.length)));
}

/**
 * The text of `META_EXTTEXTOUT`, `EMR_EXTTEXTOUTA` or `EMR_EXTTEXTOUTW` (`HwmfText.WmfExtTextOut.getText`, lines 482 to
 * 488): every byte read decoded (a WMF's pad byte, an EMF's bytes to its dx array or its end), cut to the record's count
 * in characters; nothing where the record holds no string POI reads.
 */
async function extTextOutText(r: TextRecord, charset: string): Promise<string> {
  if (r.raw === undefined) return '';
  const s = await decodeCodePage(charset, r.raw);
  const n = Math.min(s.length, r.length);
  // String.substring(0, n): a negative end refused
  if (n < 0) throw new MetafileUnreadable('begin 0, end ' + n + ', length ' + s.length);
  return s.substring(0, n);
}

/**
 * Java's `Character.isWhitespace` for a UTF-16 unit: a space, line or paragraph separator but the no-break ones (U+00A0,
 * U+2007, U+202F), or U+0009 to U+000D and U+001C to U+001F.
 */
function javaWhitespace(c: number): boolean {
  if (c === 0x20 || (c >= 0x09 && c <= 0x0d) || (c >= 0x1c && c <= 0x1f)) return true;
  if (c === 0xa0 || c === 0x2007 || c === 0x202f) return false;
  return c === 0x1680 || (c >= 0x2000 && c <= 0x200a) || c === 0x2028 || c === 0x2029 || c === 0x205f || c === 0x3000;
}

/** A record's text as a line (`InspectImages.line`): trailing NULs (its padding, decoded) dropped; all white space is no line. */
function line(out: string[], s: string): void {
  let end = s.length;
  while (end > 0 && s.charCodeAt(end - 1) === 0) end--;
  const t = s.substring(0, end);
  for (let i = 0; i < t.length; i++) {
    if (!javaWhitespace(t.charCodeAt(i))) {
      out.push(t);
      return;
    }
  }
}

/** A placeable WMF's key, or a WMF header's type (1 or 2) and its size in words (9) (`InspectImages.isWmf`). */
export function isWmf(d: Uint8Array): boolean {
  if (d.length < 4) return false;
  if (d[0] === 0xd7 && d[1] === 0xcd && d[2] === 0xc6 && d[3] === 0x9a) return true;
  return (d[0] === 1 || d[0] === 2) && d[1] === 0 && d[2] === 9 && d[3] === 0;
}

/**
 * The lines of a metafile's text, one per text record with characters, in record order (docx4j's
 * `InspectImages.metafileText`): a WMF's where the bytes begin with a WMF header (placeable or not), else an EMF's.
 *
 * - A WMF's `META_TEXTOUT` and `META_EXTTEXTOUT`, an EMF's `EMR_EXTTEXTOUTA` and `EMR_EXTTEXTOUTW`, decoded as the record
 *   says: a W record as UTF-16, the others in the code page of the character set of the font selected when the record
 *   plays. The object table is kept as GDI keeps it: a WMF object takes the lowest free slot, an EMF font the slot its
 *   record names, and a stock font is ANSI.
 * - Left out: a glyph-index record (`ETO_GLYPH_INDEX`), and an 8-bit record drawn with a SYMBOL-charset font, whose
 *   bytes are the face's glyph codes. An `EMR_EXTTEXTOUTW` is kept whatever its font (CR-036 section 2.6.3, decided (a)).
 * - Trailing NULs are dropped, and a record whose text is all white space (Java's `Character.isWhitespace`) is no line.
 *
 * Rejects where docx4j's decoder throws (a header it can't read, a record type it doesn't know, a record reading past its
 * size or the file's end, a text or font record it can't read), and where the code page has no decoder: the walk skips
 * the part as `unreadable`. A record header that can't be read, or `META_EOF` and `EMR_EOF`, ends the file.
 */
export async function metafileText(data: Uint8Array): Promise<string[]> {
  return isWmf(data) ? wmfText(readWmf(data)) : emfText(readEmf(data));
}

/** `InspectImages.wmfText`: the records played over the object table, `HwmfGraphics.addObjectTableEntry`'s. */
async function wmfText(records: MetafileRecord[]): Promise<string[]> {
  const out: string[] = [];
  const table: (MetafileRecord | null)[] = [];
  let charset = ANSI;
  let symbol = false;
  for (const r of records) {
    if (r.kind === 'object') {
      const slot = table.indexOf(null);
      if (slot < 0) table.push(r);
      else table[slot] = r;
    } else if (r.kind === 'select') {
      const e = r.index >= 0 && r.index < table.length ? table[r.index] : null;
      if (e != null && e.kind === 'object' && e.lfCharSet !== undefined) {
        symbol = e.lfCharSet === SYMBOL_CHARSET;
        charset = codePage(e.lfCharSet);
      }
    } else if (r.kind === 'delete') {
      if (r.index >= 0 && r.index < table.length) table[r.index] = null;
    } else if (r.kind === 'text' && r.type === META_EXTTEXTOUT) {
      if (!symbol && !r.glyphIndex) line(out, await extTextOutText(r, charset));
    } else if (r.kind === 'text') {
      if (!symbol) line(out, await textOutText(r, charset));
    }
  }
  return out;
}

/** `InspectImages.emfText`: the records played over the EMF object table, each font in the slot its record names. */
async function emfText(records: MetafileRecord[]): Promise<string[]> {
  const out: string[] = [];
  const table = new Map<number, number>();
  let charset = ANSI;
  let symbol = false;
  for (const r of records) {
    if (r.kind === 'font') {
      table.set(r.slot, r.lfCharSet);
    } else if (r.kind === 'select') {
      if (r.index < 0) {
        // a stock object: a stock font is ANSI, another kind selects no font
        for (const f of STOCK_FONTS) {
          if ((r.index & 0x7fffffff) === f) {
            symbol = false;
            charset = ANSI;
          }
        }
      } else {
        const cs = table.get(r.index);
        if (cs !== undefined) {
          symbol = cs === SYMBOL_CHARSET;
          charset = codePage(cs);
        }
      }
    } else if (r.kind === 'delete') {
      table.delete(r.index);
    } else if (r.kind === 'text' && r.type === EMR_EXTTEXTOUTW) {
      if (!r.glyphIndex) line(out, await extTextOutText(r, UTF_16LE));
    } else if (r.kind === 'text') {
      if (!symbol && !r.glyphIndex) line(out, await extTextOutText(r, charset));
    }
  }
  return out;
}

// --- WMF: HwmfPicture's framing -----------------------------------------------------------------------------------------

/**
 * A WMF's records as `HwmfPicture`'s constructor (hwmf/usermodel/HwmfPicture.java, lines 95 to 150) reads them: the
 * placeable header if its key is there, the standard header, then each record's size (in words) and function. A size or
 * function that can't be read, or a size past `Integer.MAX_VALUE` bytes, ends the file with the records before it, as POI
 * logs "unexpected eof" and stops (lines 104 to 117); `META_EOF` ends it; a function `HwmfRecordType` doesn't know refuses
 * the file ("unexpected record type", line 122; its "unsupported record type", line 128, is `eof` alone, already ended).
 * A record whose reader reads past its size is refused (line 137), as is one whose rest isn't in the file (line 141).
 */
function readWmf(data: Uint8Array): MetafileRecord[] {
  const s = new LittleEndianReader(data);
  readWmfHeaders(s);
  const records: MetafileRecord[] = [];
  for (;;) {
    if (s.available() < 4) break;
    const size = s.u32() * 2;
    if (size > MAX_INT) break;
    if (s.available() < 2) break;
    const fn = s.i16();
    if (!WMF_TYPES.has(fn)) throw new MetafileUnreadable('unexpected record type: ' + fn);
    if (fn === META_EOF) break;
    let consumed = 6;
    switch (fn) {
      case META_TEXTOUT: consumed += readTextOut(s, records); break;
      case META_EXTTEXTOUT: consumed += readExtTextOut(s, size, records); break;
      case META_CREATEFONTINDIRECT: consumed += readWmfFont(s, records); break;
      case META_SELECTOBJECT: records.push({ kind: 'select', index: s.u16() }); consumed += 2; break;
      case META_DELETEOBJECT: records.push({ kind: 'delete', index: s.u16() }); consumed += 2; break;
      default:
        // read past by its size (D13 (a)); an object record still takes its slot
        if (WMF_OBJECT_RECORDS.has(fn)) records.push({ kind: 'object', lfCharSet: undefined });
    }
    const remaining = size - consumed;
    if (remaining < 0) {
      throw new MetafileUnreadable('read too many bytes. record size: ' + size + '; comsumed size: ' + consumed);
    }
    if (remaining > 0 && s.available() < remaining) {
      // IOUtils.skipFully: what it skipped, -1 for nothing
      throw new MetafileUnreadable('Tried to skip ' + remaining + ' but skipped: ' + (s.available() || -1));
    }
    s.pos += remaining;
  }
  return records;
}

/**
 * `HwmfPlaceableHeader.readHeader` (lines 88 to 97) and its constructor (lines 39 to 86): the key, then ten words, a zero
 * `Inch` refused, and a pad word skipped where it is zero; then `HwmfHeader` (hwmf/record/HwmfHeader.java, lines 53 to
 * 103): a type of 1 or 2, else refused, nine words in all, and what its `HeaderSize` names beyond them skipped as far as
 * the file goes.
 */
function readWmfHeaders(s: LittleEndianReader): void {
  if (s.i32() === int32(0x9ac6cdd7)) {
    s.i16(); // HWmf
    s.i16(); s.i16(); s.i16(); s.i16(); // BoundingBox
    const unitsPerInch = s.u16();
    if (unitsPerInch === 0) throw new MetafileUnreadable('Invalid WMF placeable header unitsPerInch: 0');
    s.i32(); // Reserved
    s.i16(); // Checksum
    const mark = s.pos;
    if (s.i16() !== 0) s.pos = mark;
  } else {
    s.pos = 0;
  }
  const type = s.u16();
  if (type < 1 || type > 2) throw new MetafileUnreadable('Not a valid WMF header. Type: 0x' + type.toString(16));
  const headerSize = s.u16();
  s.u16(); // Version
  s.i32(); // Size
  s.u16(); // NumberOfObjects
  s.u32(); // MaxRecord
  s.u16(); // NumberOfMembers
  s.skip(headerSize * 2 - 18);
}

/**
 * `META_TEXTOUT` (`HwmfText.WmfTextOut.init`, lines 223 to 235): its signed length, the string padded to a word (a
 * negative padded length refused), and the start point.
 */
function readTextOut(s: LittleEndianReader, records: MetafileRecord[]): number {
  const length = s.i16();
  const padded = length + (length & 1);
  if (padded < 0) throw new MetafileUnreadable("Can't allocate an array of length < 0, but had " + padded);
  const raw = s.bytes(padded);
  s.i16(); // YStart
  s.i16(); // XStart
  records.push({ kind: 'text', type: META_TEXTOUT, raw, length, glyphIndex: false });
  return 6 + raw.length;
}

/**
 * `META_EXTTEXTOUT` (`HwmfText.WmfExtTextOut.init`, lines 438 to 474): the point, the signed length, the options, the
 * rectangle only where the options name one and the record has room for it, the string padded to a word, and as much of
 * the dx array as the record holds.
 */
function readExtTextOut(s: LittleEndianReader, recordSize: number, records: MetafileRecord[]): number {
  const remainingRecordSize = int32(recordSize - 6);
  s.i16(); s.i16(); // Y, X
  let size = 4;
  const length = s.i16();
  size += 2;
  const options = s.u16();
  size += 2;
  if ((options & ETO_OPAQUE_OR_CLIPPED) !== 0 && size + 8 <= remainingRecordSize) {
    s.i16(); s.i16(); s.i16(); s.i16();
    size += 8;
  }
  const padded = length + (length & 1);
  if (padded < 0) throw new MetafileUnreadable("Can't allocate an array of length < 0, but had " + padded);
  const raw = s.bytes(padded);
  size += raw.length;
  records.push({ kind: 'text', type: META_EXTTEXTOUT, raw, length, glyphIndex: (options & ETO_GLYPH_INDEX) !== 0 });
  if (size >= remainingRecordSize) return size;
  const dxLen = Math.min(length, Math.trunc((remainingRecordSize - size) / 2));
  for (let i = 0; i < dxLen; i++) {
    s.i16();
    size += 2;
  }
  return size;
}

/**
 * `META_CREATEFONTINDIRECT`'s LOGFONT (`HwmfFont.init`, hwmf/record/HwmfFont.java, lines 403 to 427): eighteen bytes, the
 * character set among them, then the face name, read a byte at a time to a NUL or 0xFF; 32 bytes without one refuse the
 * record ("Font facename can't be determined", `readString`, lines 521 to 535).
 */
function readWmfFont(s: LittleEndianReader, records: MetafileRecord[]): number {
  s.i16(); s.i16(); s.i16(); s.i16(); s.i16(); // Height, Width, Escapement, Orientation, Weight
  s.u8(); s.u8(); s.u8(); // Italic, Underline, StrikeOut
  const lfCharSet = s.u8();
  s.u8(); s.u8(); s.u8(); s.u8(); // OutPrecision, ClipPrecision, Quality, PitchAndFamily
  let readBytes = 0;
  let b: number;
  do {
    if (readBytes === 32) throw new MetafileUnreadable("Font facename can't be determined.");
    b = s.u8();
    readBytes++;
  } while (b !== 0 && b !== 0xff && readBytes <= 32);
  records.push({ kind: 'object', lfCharSet });
  return 18 + readBytes;
}

// --- EMF: HemfRecordIterator's framing ----------------------------------------------------------------------------------

/**
 * An EMF's records as `HemfPicture.getRecords` (hemf/usermodel/HemfPicture.java, lines 97 to 115) reads them through
 * `HemfRecordIterator._next` (hemf/record/emf/HemfRecordIterator.java, lines 62 to 98): each record's type and size,
 * where a header that can't be read ends the file; a type `HemfRecordType` doesn't define refuses it ("Undefined record of
 * type"); the record read, one reading past its size refused ("Record limit exceeded") and its rest skipped, refused
 * where it isn't in the file; `EMR_EOF` read and then the end. No record need come first: POI reads an `EMR_HEADER`
 * wherever one stands, and a file whose first record is another is read all the same.
 */
function readEmf(data: Uint8Array): MetafileRecord[] {
  const s = new LittleEndianReader(data);
  const records: MetafileRecord[] = [];
  for (;;) {
    if (s.available() < 8) break;
    const type = s.u32();
    const recordSize = s.u32();
    if (!isEmfType(type)) throw new MetafileUnreadable('Undefined record of type: ' + type);
    const remBytes = recordSize - EMR_HEADER_SIZE;
    let readBytes: number;
    switch (type) {
      case EMR_HEADER: readBytes = readEmfHeader(s, remBytes); break;
      case EMR_EOF: readBytes = readEmfEof(s, remBytes); break;
      case EMR_SELECTOBJECT: records.push({ kind: 'select', index: s.i32() }); readBytes = 4; break;
      case EMR_DELETEOBJECT: records.push({ kind: 'delete', index: int32(s.u32()) }); readBytes = 4; break;
      case EMR_EXTCREATEFONTINDIRECTW: readBytes = readEmfFont(s, remBytes, records); break;
      case EMR_EXTTEXTOUTA:
      case EMR_EXTTEXTOUTW: readBytes = readEmfText(s, type, remBytes, records); break;
      default: readBytes = 0; // read past by its size (D13 (a))
    }
    if (readBytes > remBytes) {
      throw new MetafileUnreadable('Record limit exceeded - readBytes: ' + readBytes + ' / remBytes: ' + remBytes);
    }
    s.skipFully(int32(remBytes - readBytes));
    if (type === EMR_EOF) break;
  }
  return records;
}

/**
 * `EMR_HEADER` (`HemfHeader.init`, hemf/record/emf/HemfHeader.java, lines 141 to 205): the bounds and frame, the " EMF"
 * signature (else refused), the counts, the description's bounds checked and the description read where it has one, and
 * the two extensions where the record has room.
 */
function readEmfHeader(s: LittleEndianReader, recordSize: number): number {
  for (let i = 0; i < 8; i++) s.i32(); // Bounds, Frame
  let size = 32;
  const signature = s.i32();
  if (signature !== 0x464d4520) throw new MetafileUnreadable('bad record signature: ' + signature);
  s.i32(); // Version
  s.u32(); // Bytes
  s.u32(); // Records
  s.u16(); // Handles
  s.skipFully(2); // Reserved
  const nDescription = s.u32();
  const offDescription = s.u32();
  s.u32(); // nPalEntries
  size += 32;
  s.i32(); s.i32(); // Device
  s.i32(); s.i32(); // Millimeters
  size += 16;
  if (nDescription > 0 && offDescription > 0) {
    const skip = offDescription - (size + EMR_HEADER_SIZE);
    const descriptionBytes = (nDescription - 1) * 2;
    const descriptionEnd = offDescription + nDescription * 2;
    if (skip < 0 || descriptionEnd > recordSize + EMR_HEADER_SIZE || skip + descriptionBytes > MAX_INT) {
      throw new MetafileUnreadable('Invalid EMF header description bounds');
    }
    if (descriptionBytes > Math.min(recordSize, MAX_INT)) {
      throw new MetafileUnreadable('Tried to allocate an array of length ' + descriptionBytes);
    }
    const mark = s.pos;
    s.skipFully(skip);
    s.bytes(descriptionBytes);
    s.pos = mark;
  }
  if (size + 12 <= recordSize) {
    s.u32(); s.u32(); s.u32(); // cbPixelFormat, offPixelFormat, bOpenGL
    size += 12;
  }
  if (size + 8 <= recordSize) {
    s.i32(); s.i32(); // Micrometers
    size += 8;
  }
  return size;
}

/**
 * `EMR_EOF` (`HemfMisc.EmfEof.init`, hemf/record/emf/HemfMisc.java, from line 116): its palette entries where it has
 * some, an offset before its fields or a palette past its size refused, and its last size.
 */
function readEmfEof(s: LittleEndianReader, recordSize: number): number {
  const nPalEntries = int32(s.u32());
  const offPalEntries = int32(s.u32());
  let size = 8;
  if (nPalEntries > 0 && offPalEntries > 0) {
    const undefinedSpace1 = offPalEntries - (size + EMR_HEADER_SIZE);
    if (undefinedSpace1 < 0) throw new MetafileUnreadable('Provided record is invalid, offPalEntries: ' + offPalEntries);
    s.skipFully(undefinedSpace1);
    size += undefinedSpace1;
    for (let i = 0; i < nPalEntries; i++) {
      s.bytes(4);
      size += 4;
    }
    const undefinedSpace2 = int32(recordSize - size - 4);
    if (undefinedSpace2 < 0) throw new MetafileUnreadable('Provided record is invalid, recordSize: ' + recordSize);
    s.skipFully(undefinedSpace2);
    size += undefinedSpace2;
  }
  s.u32(); // SizeLast
  size += 4;
  return size;
}

/**
 * `EMR_EXTCREATEFONTINDIRECTW` (`HemfText.EmfExtCreateFontIndirectW.init`, lines 332 to 338): the slot, then the LOGFONT
 * and what follows it (`HemfFont.init`, hemf/record/emf/HemfFont.java, lines 248 to 483). Its names are 32, 64 and 32
 * UTF-16 units, each refused where no unit pair ends it (`readString`, lines 527 to 543); the full name, style and the
 * rest are read only past a bare LOGFONT's 92 bytes, a panose form at exactly 320 (each of its ten values within its
 * enumeration, else refused), the design-vector form otherwise.
 */
function readEmfFont(s: LittleEndianReader, recordSize: number, records: MetafileRecord[]): number {
  const slot = int32(s.u32());
  const fontSize = int32(recordSize - 4);
  for (let i = 0; i < 5; i++) s.i32(); // Height, Width, Escapement, Orientation, Weight
  s.u8(); s.u8(); s.u8(); // Italic, Underline, StrikeOut
  const lfCharSet = s.u8();
  s.u8(); s.u8(); s.u8(); s.u8(); // OutPrecision, ClipPrecision, Quality, PitchAndFamily
  let size = 28;
  utf16Name(s, 32, 'facename');
  size += 64;
  if (fontSize > 92) {
    utf16Name(s, 64, 'fullname');
    size += 128;
    utf16Name(s, 32, 'style');
    size += 64;
    if (fontSize === 320) {
      for (let i = 0; i < 6; i++) s.i32(); // Version, StyleSize, Match, Reserved, VendorId, Culture
      for (const n of PANOSE_VALUES) {
        const v = s.u8();
        if (v >= n) throw new MetafileUnreadable('Index ' + v + ' out of bounds for length ' + n);
      }
      if (s.available() < 2) throw new MetafileUnreadable("Didn't skip 2");
      s.pos += 2;
      size += 36;
    } else {
      utf16Name(s, 32, 'script');
      size += 64;
      s.i32(); // Signature
      const numAxes = s.i32();
      size += 8;
      if (numAxes >= 0 && numAxes <= 16) {
        for (let i = 0; i < numAxes; i++) s.i32();
        size += numAxes * 4;
      }
    }
  }
  records.push({ kind: 'font', slot, lfCharSet });
  return size + 4;
}

/** `HemfFont.readString`: `limit` UTF-16 units read whole, refused where no pair is 0x0000 or holds a 0xFF byte. */
function utf16Name(s: LittleEndianReader, limit: number, name: string): void {
  const buf = s.bytes(limit * 2);
  for (let i = 0; i < buf.length; i += 2) {
    const b1 = buf[i]!;
    const b2 = buf[i + 1]!;
    if ((b1 === 0 && b2 === 0) || b1 === 0xff || b2 === 0xff) return;
  }
  throw new MetafileUnreadable('Font ' + name + " can't be determined.");
}

/**
 * `EMR_EXTTEXTOUTA` and `EMR_EXTTEXTOUTW` (`HemfText.EmfExtTextOutA.init`, lines 103 to 197): a size past
 * `Integer.MAX_VALUE` refused; the bounds; a graphics mode of 1 or 2, else refused (POI indexes its enumeration); the
 * scales and reference; the count, the string's offset and the options (the rectangle where they name one); the dx
 * array's offset. Then the string and the dx array in the order their offsets give: the string read from `offString` to
 * the dx array, or to the record's end where the dx array comes first or there is none, refused where that span is
 * negative or past `HemfText.MAX_RECORD_LENGTH`; Java's `int` arithmetic, `toIntExact`'s refusals included.
 */
function readEmfText(s: LittleEndianReader, type: number, recordSize: number, records: MetafileRecord[]): number {
  if (recordSize < 0 || MAX_INT <= recordSize) {
    throw new MetafileUnreadable('recordSize must be a positive integer (0-0x7FFFFFFF)');
  }
  s.i32(); s.i32(); s.i32(); s.i32(); // Bounds, ignored
  let size = 16;
  const graphicsMode = s.i32();
  if (graphicsMode !== 1 && graphicsMode !== 2) {
    throw new MetafileUnreadable('Index ' + int32(graphicsMode - 1) + ' out of bounds for length 2');
  }
  size += 4;
  s.i32(); s.i32(); // exScale, eyScale
  size += 8;
  s.i32(); s.i32(); // Reference
  size += 8;
  const length = int32(s.u32());
  const offString = int32(s.u32());
  size += 8;
  const options = int32(s.u32());
  size += 4;
  if ((options & ETO_OPAQUE_OR_CLIPPED) !== 0) {
    s.i32(); s.i32(); s.i32(); s.i32(); // Rectangle
    size += 16;
  }
  const offDx = int32(s.u32());
  size += 4;
  const order = offDx < offString ? 'ds' : 'sd';
  let strEnd = offDx <= EMR_HEADER_SIZE ? recordSize : offDx - EMR_HEADER_SIZE;
  let raw: Uint8Array | undefined;
  for (const op of order) {
    if (op === 'd') {
      const undefinedSpace2 = int32(offDx - (size + EMR_HEADER_SIZE));
      if (offDx > 0 && undefinedSpace2 >= 0 && offDx - EMR_HEADER_SIZE < recordSize) {
        s.skipFully(undefinedSpace2);
        size += undefinedSpace2;
        const maxSize = int32(Math.min(offDx < offString ? offString - EMR_HEADER_SIZE : recordSize, recordSize));
        while (size <= maxSize - 4) {
          s.u32();
          size += 4;
        }
      }
      strEnd = recordSize;
    } else {
      const undefinedSpace1 = toIntExact(offString - (size + EMR_HEADER_SIZE));
      if (offString > 0 && undefinedSpace1 >= 0 && offString - EMR_HEADER_SIZE < recordSize) {
        s.skipFully(undefinedSpace1);
        size += undefinedSpace1;
        const maxSize = toIntExact(Math.min(recordSize, strEnd) - size);
        if (maxSize < 0) throw new MetafileUnreadable("Can't allocate an array of length < 0, but had " + maxSize);
        if (maxSize > EMF_TEXT_MAX) throw new MetafileUnreadable('Tried to allocate an array of length ' + maxSize);
        raw = s.bytes(maxSize);
        size += maxSize;
      }
    }
  }
  records.push({ kind: 'text', type, raw, length, glyphIndex: (options & ETO_GLYPH_INDEX) !== 0 });
  return size;
}

/** Java's `Math.toIntExact`: refused outside an `int`'s range. */
function toIntExact(n: number): number {
  if (n < -0x80000000 || n > MAX_INT) throw new MetafileUnreadable('integer overflow');
  return n;
}
