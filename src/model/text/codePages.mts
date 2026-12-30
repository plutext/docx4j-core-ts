// CR-036 section 2.6.3, D11: the code pages a metafile's text records are decoded in, as docx4j decodes them.

/** A double-byte page's generated module (scripts/generate-code-pages.mjs). */
interface DoubleBytePage {
  readonly LEAD_RANGES: readonly number[];
  readonly SINGLES: string;
  readonly PAIRS: string;
}

type Decoder = (bytes: Uint8Array) => string;

/** Each double-byte page's module, imported the first time a string is decoded in it. */
const DOUBLE_BYTE_PAGES: { readonly [charset: string]: () => Promise<DoubleBytePage> } = {
  'windows-31j': () => import('./codePages.windows-31j.generated.mjs'),
  'x-windows-949': () => import('./codePages.x-windows-949.generated.mjs'),
  'x-Johab': () => import('./codePages.x-Johab.generated.mjs'),
  GBK: () => import('./codePages.GBK.generated.mjs'),
  'x-windows-950': () => import('./codePages.x-windows-950.generated.mjs'),
};

const decoders = new Map<string, Promise<Decoder>>();

/**
 * `bytes` decoded in `charset` as docx4j decodes a metafile's text record: Java's `new String(bytes, charset)`, the call
 * docx4j's copy of Apache POI makes in `HwmfText`'s `WmfTextOut.getText(Charset)` and `WmfExtTextOut.getText(Charset)`
 * (which `HemfText`'s `EmfExtTextOutA` and `EmfExtTextOutW` inherit). `WmfExtTextOut.getText` then cuts the result to the
 * record's character count, which is the caller's to do.
 *
 * The charsets are the ones docx4j's `InspectImages.CHARSETS` names, by their JDK names: `windows-1250` to
 * `windows-1258`, `x-windows-874`, `x-MacRoman`, `windows-31j`, `x-windows-949`, `x-Johab`, `GBK` and `x-windows-950`;
 * and `UTF-16LE`, a W record's. Any other name is refused. The pages are tables generated from what JDK 21's charsets
 * give, malformed input included (CR-036 D11), not the runtime's `TextDecoder`, whose pages differ from Java's and from
 * one another's runtimes: a byte a single-byte page has no character for is U+FFFD; a double-byte page's undefined pair
 * is U+FFFD for both bytes or U+FFFD with the second byte read again, as Java's decoder has it, and a lead byte at the end
 * U+FFFD. UTF-16LE is decoded here too, as Java decodes it: a byte order mark kept, a high surrogate before a unit that is
 * no low surrogate one U+FFFD for both units, and a lone surrogate or an odd byte at the end U+FFFD. A double-byte page's
 * table is imported the first time a string is decoded in it, and kept.
 */
export async function decodeCodePage(charset: string, bytes: Uint8Array): Promise<string> {
  return (await decoderOf(charset))(bytes);
}

/** windows-1252's characters for 0x80 to 0x9F, as Java has them: U+FFFD for the five it leaves undefined. */
const WINDOWS_1252_HIGH = '\u20AC\uFFFD\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\uFFFD\u017D\uFFFD'
  + '\uFFFD\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\uFFFD\u017E\u0178';

/**
 * `bytes` as windows-1252, without waiting: `decodeCodePage('windows-1252', bytes)`. Not the runtime's `TextDecoder`, which
 * on Node 20 reads the label as ISO-8859-1, so that a curly quotation mark comes out as a control character.
 */
export function decodeWindows1252(bytes: Uint8Array): string {
  let s = '';
  for (let i = 0; i < bytes.length; i += 8192) {
    s += String.fromCharCode(...bytes.subarray(i, i + 8192));
  }
  return s.replace(/[\x80-\x9f]/g, (c) => WINDOWS_1252_HIGH[c.charCodeAt(0) - 0x80]!);
}

function decoderOf(charset: string): Promise<Decoder> {
  let decoder = decoders.get(charset);
  if (decoder === undefined) {
    decoder = load(charset);
    decoders.set(charset, decoder);
    decoder.catch(() => decoders.delete(charset));
  }
  return decoder;
}

async function load(charset: string): Promise<Decoder> {
  if (charset === 'UTF-16LE') return utf16le;
  const doubleByte = Object.prototype.hasOwnProperty.call(DOUBLE_BYTE_PAGES, charset) ? DOUBLE_BYTE_PAGES[charset] : undefined;
  if (doubleByte !== undefined) return doubleByteDecoder(await doubleByte());
  const { SINGLE_BYTE_PAGES } = await import('./codePages.singleByte.generated.mjs');
  const high = Object.prototype.hasOwnProperty.call(SINGLE_BYTE_PAGES, charset) ? SINGLE_BYTE_PAGES[charset] : undefined;
  if (high === undefined) {
    throw new RangeError(`Not a charset docx4j decodes a metafile's text in: ${charset} (CR-036 D11)`);
  }
  return singleByteDecoder(high);
}

/** A single-byte page: 0x00 to 0x7F ASCII, 0x80 to 0xFF the generated table's. */
function singleByteDecoder(high: string): Decoder {
  const table = new Uint16Array(256);
  for (let b = 0; b < 0x80; b++) table[b] = b;
  for (let b = 0x80; b < 0x100; b++) table[b] = high.charCodeAt(b - 0x80);
  return (bytes) => {
    const units = new Uint16Array(bytes.length);
    for (let i = 0; i < bytes.length; i++) units[i] = table[bytes[i]!]!;
    return stringOf(units, bytes.length);
  };
}

/** A double-byte cell: U+FFFD, and the byte after the lead byte read again. */
const REREAD = -1;

/**
 * A double-byte page, a state machine over a byte and the byte after it: a byte that is no lead gives its character; a
 * lead byte at the end gives its single cell, U+FFFD; a lead byte gives its pair's cell for the byte after it, a code
 * unit for both bytes or `REREAD`.
 */
function doubleByteDecoder(page: DoubleBytePage): Decoder {
  const single = decodeCells(page.SINGLES, 256);
  const leadIndex = new Int16Array(256).fill(-1);
  let leads = 0;
  for (let r = 0; r < page.LEAD_RANGES.length; r += 2) {
    for (let b = page.LEAD_RANGES[r]!; b <= page.LEAD_RANGES[r + 1]!; b++) leadIndex[b] = leads++;
  }
  const pairs = decodeCells(page.PAIRS, leads * 256);
  return (bytes) => {
    const units = new Uint16Array(bytes.length);
    let o = 0;
    for (let i = 0; i < bytes.length;) {
      const b = bytes[i]!;
      const lead = leadIndex[b]!;
      if (lead < 0 || i + 1 === bytes.length) {
        units[o++] = single[b]!;
        i++;
        continue;
      }
      const cell = pairs[lead * 256 + bytes[i + 1]!]!;
      if (cell === REREAD) {
        units[o++] = 0xfffd;
        i++;
      } else {
        units[o++] = cell;
        i += 2;
      }
    }
    return stringOf(units, o);
  };
}

/** The digits of a generated cell stream, six bits each: five of the value, low first, and whether another follows. */
const ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';

/**
 * A generated cell stream read: operations, each a varint `(count - 1) * 4 + kind`; kind 0 is `count` cells `REREAD`, 1
 * `count` cells U+FFFD, 2 `count` consecutive code units from the last code unit read plus a zigzag varint, and 3
 * `count` code units, each the last plus a zigzag varint. The last code unit starts at 0.
 */
function decodeCells(stream: string, count: number): Int32Array {
  const cells = new Int32Array(count);
  let p = 0;
  let prev = 0;
  const next = (): number => {
    let v = 0;
    let shift = 0;
    let d: number;
    do {
      d = ALPHABET.indexOf(stream.charAt(p++));
      if (d < 0) throw new Error('A code page table is corrupt');
      v |= (d & 31) << shift;
      shift += 5;
    } while (d & 32);
    return v;
  };
  const signed = (v: number): number => (v & 1 ? -((v + 1) >> 1) : v >> 1);
  let i = 0;
  while (i < count) {
    const op = next();
    const kind = op & 3;
    const length = (op >> 2) + 1;
    if (kind === 0 || kind === 1) {
      cells.fill(kind === 0 ? REREAD : 0xfffd, i, i + length);
      i += length;
    } else if (kind === 2) {
      let v = prev + signed(next());
      for (let k = 0; k < length; k++) cells[i++] = v++;
      prev = v - 1;
    } else {
      for (let k = 0; k < length; k++) {
        prev += signed(next());
        cells[i++] = prev;
      }
    }
  }
  if (i !== count || p !== stream.length) throw new Error('A code page table is corrupt');
  return cells;
}

/**
 * UTF-16LE as Java's `UTF_16LE` decoder reads it through `new String(bytes, charset)` (held to JDK 21 by the generator's
 * `--check`): every unit kept but a surrogate out of a pair, a high surrogate before a unit that is no low surrogate one
 * U+FFFD for both, one with less than a unit after it one U+FFFD for the rest, and an odd byte at the end U+FFFD. Not
 * `TextDecoder`, which drops a byte order mark and reads the unit after a lone high surrogate again.
 */
function utf16le(bytes: Uint8Array): string {
  const n = bytes.length;
  const units = new Uint16Array((n >> 1) + 1);
  let o = 0;
  let i = 0;
  while (i + 1 < n) {
    const c = bytes[i]! | (bytes[i + 1]! << 8);
    if (c >= 0xd800 && c <= 0xdbff) {
      if (n - i < 4) {
        units[o++] = 0xfffd;
        i = n;
        break;
      }
      const c2 = bytes[i + 2]! | (bytes[i + 3]! << 8);
      if (c2 >= 0xdc00 && c2 <= 0xdfff) {
        units[o++] = c;
        units[o++] = c2;
      } else {
        units[o++] = 0xfffd;
      }
      i += 4;
    } else {
      units[o++] = c >= 0xdc00 && c <= 0xdfff ? 0xfffd : c;
      i += 2;
    }
  }
  if (i < n) units[o++] = 0xfffd;
  return stringOf(units, o);
}

function stringOf(units: Uint16Array, length: number): string {
  let s = '';
  for (let i = 0; i < length; i += 8192) s += String.fromCharCode(...units.subarray(i, Math.min(length, i + 8192)));
  return s;
}
