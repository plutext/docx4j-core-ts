// CR-036 phase 3 (section 2.6.1, D4): an embedded face, docx4j's InspectFace (CR-050 D18), ported line for line. Only the
// package's own bytes are read, never an installed font, and no font library is used: the nine tables the tests read, at
// Java's int arithmetic (a 32-bit read is signed, as docx4j's u32 is, and a sum wraps), so a hostile face reads as it
// does in docx4j. Imported by the walk only when a package embeds a face (section 2.6.4).

/** A face whose outlines are not TrueType's (`CFF`, a collection): its glyphs are not tested (docx4j `NotTrueType`), skipped `not_decoded`. */
export class NotTrueType extends Error {
  constructor(what: string) {
    super(what);
    this.name = 'NotTrueType';
  }
}

/** A face whose tables, as held, would pass what the inspection's total has left (docx4j `OverBudget`): the inspection stops. */
export class OverBudget extends Error {
  constructor() {
    super('limit.total_bytes');
    this.name = 'OverBudget';
  }
}

/** A face that can't be read: docx4j's `IOException` ("a truncated font", "no head table", ...), skipped `unreadable`. */
export class FaceUnreadable extends Error {
  constructor(what: string) {
    super(what);
    this.name = 'FaceUnreadable';
  }
}

/** The tables read; any other in the directory is not kept, so a directory of 65,535 entries costs nothing. */
const TABLES = new Set(['head', 'maxp', 'loca', 'glyf', 'hhea', 'hmtx', 'cmap', 'post', 'GSUB']);

/**
 * The code points a face's `cmap` subtables may map, together, at most: a hostile range costs no more. Nine times the
 * most any of the layout-fidelity corpora's 97 embedded faces maps (28,737).
 */
const CMAP_BUDGET = 0x40000;
/** The `cmap` encoding records read, at most (a face has a handful). */
const CMAP_RECORDS = 64;
/** The `GSUB` subtables one glyph's substitutions read, at most. */
const GSUB_BUDGET = 4096;

/** The standard Macintosh glyph order, which `post` format 2's indices below 258 name (fontTools' standardGlyphOrder). */
const MAC_GLYPH_NAMES = [
  '.notdef', '.null', 'nonmarkingreturn', 'space', 'exclam', 'quotedbl', 'numbersign', 'dollar', 'percent', 'ampersand',
  'quotesingle', 'parenleft', 'parenright', 'asterisk', 'plus', 'comma', 'hyphen', 'period', 'slash', 'zero',
  'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'colon',
  'semicolon', 'less', 'equal', 'greater', 'question', 'at', 'A', 'B', 'C', 'D',
  'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N',
  'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X',
  'Y', 'Z', 'bracketleft', 'backslash', 'bracketright', 'asciicircum', 'underscore', 'grave', 'a', 'b',
  'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j', 'k', 'l',
  'm', 'n', 'o', 'p', 'q', 'r', 's', 't', 'u', 'v',
  'w', 'x', 'y', 'z', 'braceleft', 'bar', 'braceright', 'asciitilde', 'Adieresis', 'Aring',
  'Ccedilla', 'Eacute', 'Ntilde', 'Odieresis', 'Udieresis', 'aacute', 'agrave', 'acircumflex', 'adieresis', 'atilde',
  'aring', 'ccedilla', 'eacute', 'egrave', 'ecircumflex', 'edieresis', 'iacute', 'igrave', 'icircumflex', 'idieresis',
  'ntilde', 'oacute', 'ograve', 'ocircumflex', 'odieresis', 'otilde', 'uacute', 'ugrave', 'ucircumflex', 'udieresis',
  'dagger', 'degree', 'cent', 'sterling', 'section', 'bullet', 'paragraph', 'germandbls', 'registered', 'copyright',
  'trademark', 'acute', 'dieresis', 'notequal', 'AE', 'Oslash', 'infinity', 'plusminus', 'lessequal', 'greaterequal',
  'yen', 'mu', 'partialdiff', 'summation', 'product', 'pi', 'integral', 'ordfeminine', 'ordmasculine', 'Omega',
  'ae', 'oslash', 'questiondown', 'exclamdown', 'logicalnot', 'radical', 'florin', 'approxequal', 'Delta', 'guillemotleft',
  'guillemotright', 'ellipsis', 'nonbreakingspace', 'Agrave', 'Atilde', 'Otilde', 'OE', 'oe', 'endash', 'emdash',
  'quotedblleft', 'quotedblright', 'quoteleft', 'quoteright', 'divide', 'lozenge', 'ydieresis', 'Ydieresis', 'fraction', 'currency',
  'guilsinglleft', 'guilsinglright', 'fi', 'fl', 'daggerdbl', 'periodcentered', 'quotesinglbase', 'quotedblbase', 'perthousand', 'Acircumflex',
  'Ecircumflex', 'Aacute', 'Edieresis', 'Egrave', 'Iacute', 'Icircumflex', 'Idieresis', 'Igrave', 'Oacute', 'Ocircumflex',
  'apple', 'Ograve', 'Uacute', 'Ucircumflex', 'Ugrave', 'dotlessi', 'circumflex', 'tilde', 'macron', 'breve',
  'dotaccent', 'ring', 'cedilla', 'hungarumlaut', 'ogonek', 'caron', 'Lslash', 'lslash', 'Scaron', 'scaron',
  'Zcaron', 'zcaron', 'brokenbar', 'Eth', 'eth', 'Yacute', 'yacute', 'Thorn', 'thorn', 'minus',
  'multiply', 'onesuperior', 'twosuperior', 'threesuperior', 'onehalf', 'onequarter', 'threequarters', 'franc', 'Gbreve', 'gbreve',
  'Idotaccent', 'Scedilla', 'scedilla', 'Cacute', 'cacute', 'Ccaron', 'ccaron', 'dcroat',
];

/** 2^18: more than the pairs a face's `cmap` may give (`CMAP_BUDGET`), so an index fits beneath a code or a place in one exact key. */
const SHIFT = 0x40000;

/** The `(code, glyph)` pairs the subtables give, in their order, each with its subtable's ordinal. */
class Pairs {
  n = 0;
  subtable = 0;
  readonly code: number[] = [];
  readonly glyph: number[] = [];
  readonly sub: number[] = [];

  add(c: number, g: number): void {
    this.code.push(c);
    this.glyph.push(g);
    this.sub.push(this.subtable);
    this.n++;
  }
}

/**
 * An embedded face, as CR-050 D18's tests read it (docx4j `InspectFace`): its `cmap` (the Unicode and symbol subtables,
 * the first to map a code winning), which glyphs have an outline (`glyf`), their advances (`hmtx`), their names (`post`
 * format 2) and the single and multiple substitutions of its `GSUB` features. TrueType outlines only: a face of another
 * kind is not read (`NotTrueType`).
 *
 * What it holds from the bytes is charged to the inspection's `limit.total_bytes` (REQ-907), since a small hostile face
 * can make tables far larger than itself: `held`, its character map compact (10 bytes a code point), 5 bytes a glyph for
 * outlines and advances, a glyph's name by its length plus 48. A face that would hold more than it is allowed is not read
 * (`OverBudget`).
 *
 * Java's arithmetic is kept: a 32-bit read is signed (`getInt32`), a sum or an offset cast to `int` wraps (`| 0`), a
 * 16-bit read is unsigned or signed as docx4j's `u16` and `s16` are. A read past the bytes is docx4j's
 * `ArrayIndexOutOfBoundsException`, "a truncated font" (`FaceUnreadable`).
 */
export class InspectFace {
  readonly unitsPerEm: number;
  private readonly view: DataView;
  private readonly tables = new Map<string, [number, number]>();
  private readonly numGlyphs: number;
  private readonly allowance: number;
  private heldBytes = 0;
  /** The character map, compact: the code points it maps in order, and each one's glyph. */
  private mapped: Int32Array = new Int32Array(0);
  private glyphs: Uint16Array = new Uint16Array(0);
  /** The indices into `mapped`, by glyph and then in the map's order (the first subtable to map a code winning). */
  private byGlyph: Int32Array = new Int32Array(0);
  private readonly advances: Uint16Array;
  private readonly outlines: Uint8Array;
  /** The post table's names (format 2), unique as fontTools makes them; undefined for another format. */
  private readonly names: string[] | undefined;
  private featureMap: Map<string, number[]> | undefined;
  /** Each glyph's substitutions, by the features asked for. */
  private readonly substituted = new Map<string, number[]>();

  /** A face read from its de-obfuscated bytes, holding at most `allowance` bytes of tables. */
  static read(data: Uint8Array, allowance = Number.POSITIVE_INFINITY): InspectFace {
    try {
      return new InspectFace(data, allowance);
    } catch (e) {
      if (e instanceof RangeError) throw new FaceUnreadable('a truncated font');
      throw e;
    }
  }

  private constructor(data: Uint8Array, allowance: number) {
    this.view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    this.allowance = allowance;
    const version = this.u32(0);
    if (version === 0x4f54544f) throw new NotTrueType('CFF outlines (OTTO)');
    if (version === 0x74746366) throw new NotTrueType('a font collection (ttcf)');
    if (version !== 0x00010000 && version !== 0x74727565) throw new FaceUnreadable('not a TrueType font');
    const n = this.u16(4);
    for (let i = 0; i < n; i++) {
      const rec = 12 + 16 * i;
      const tag = this.latin1(rec, 4);
      const offset = this.u32(rec + 8), length = this.u32(rec + 12);
      if (offset < 0 || length < 0 || offset + length > data.length) throw new FaceUnreadable(`table ${tag} out of range`);
      if (TABLES.has(tag)) this.tables.set(tag, [offset, length]);
    }
    if (!this.tables.has('glyf')) throw new NotTrueType('no glyf table');
    const head = this.table('head');
    this.unitsPerEm = this.u16(head + 18);
    const indexToLocFormat = this.s16(head + 50);
    this.numGlyphs = this.u16(this.table('maxp') + 4);
    this.hold(5 * this.numGlyphs);
    this.outlines = new Uint8Array(this.numGlyphs);
    const loca = this.table('loca'), glyf = this.table('glyf');
    for (let g = 0; g < this.numGlyphs; g++) {
      const start = indexToLocFormat === 0 ? 2 * this.u16(loca + 2 * g) : this.u32(loca + 4 * g) >>> 0;
      const end = indexToLocFormat === 0 ? 2 * this.u16(loca + 2 * g + 2) : this.u32(loca + 4 * g + 4) >>> 0;
      // no bytes is no outline; a simple glyph with no contours is none either; a composite (-1) has one
      this.outlines[g] = end > start && this.s16((glyf + start) | 0) !== 0 ? 1 : 0;
    }
    const hhea = this.table('hhea'), hmtx = this.table('hmtx');
    const metrics = this.u16(hhea + 34);
    this.advances = new Uint16Array(this.numGlyphs);
    for (let g = 0; g < this.numGlyphs; g++) this.advances[g] = metrics === 0 ? 0 : this.u16(hmtx + 4 * Math.min(g, metrics - 1));
    this.readCmap();
    this.names = this.readPost();
  }

  /** The bytes its tables hold, as charged to the inspection's total. */
  get held(): number {
    return this.heldBytes;
  }

  private hold(n: number): void {
    this.heldBytes += n;
    if (this.heldBytes > this.allowance) throw new OverBudget();
  }

  /** The glyph a code point maps to, or undefined; 0 is `.notdef`. */
  glyph(codePoint: number): number | undefined {
    let lo = 0, hi = this.mapped.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >>> 1;
      const v = this.mapped[mid]!;
      if (v < codePoint) lo = mid + 1;
      else if (v > codePoint) hi = mid - 1;
      else return this.glyphs[mid];
    }
    return undefined;
  }

  outline(glyph: number): boolean {
    return glyph >= 0 && glyph < this.numGlyphs && this.outlines[glyph] === 1;
  }

  advance(glyph: number): number {
    return glyph >= 0 && glyph < this.numGlyphs ? this.advances[glyph]! : 0;
  }

  /** The code points that map to a glyph, in the `cmap`'s order. */
  codes(glyph: number): number[] {
    let lo = 0, hi = this.byGlyph.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (this.glyphs[this.byGlyph[mid]!]! < glyph) lo = mid + 1;
      else hi = mid;
    }
    const l: number[] = [];
    for (let k = lo; k < this.byGlyph.length && this.glyphs[this.byGlyph[k]!] === glyph; k++) l.push(this.mapped[this.byGlyph[k]!]!);
    return l;
  }

  /** Whether the face names its glyphs (`post` format 2). */
  hasNames(): boolean {
    return this.names !== undefined;
  }

  /** A glyph's name (`post` format 2), or undefined. */
  name(glyph: number): string | undefined {
    return this.names === undefined || glyph < 0 || glyph >= this.names.length ? undefined : this.names[glyph];
  }

  /** The glyph count (`maxp`). */
  get glyphCount(): number {
    return this.numGlyphs;
  }

  /** The code points the `cmap` maps, ascending. */
  mappedCodePoints(): Int32Array {
    return this.mapped.slice();
  }

  /** The feature tags the `GSUB` table's DFLT and latn scripts name, sorted; none without the table or where it can't be read. */
  featureTags(): string[] {
    if (!this.tables.has('GSUB')) return [];
    try {
      return [...this.features(this.table('GSUB')).keys()].sort();
    } catch {
      return [];
    }
  }

  /**
   * What the single (type 1) and multiple (type 2) substitutions of these features give for a glyph, directly. A malformed
   * table stops the reading, and what was read before the fault stands: the list is cached before it is filled, as
   * docx4j's is.
   */
  substitutions(glyph: number, wanted: ReadonlySet<string>): readonly number[] {
    const key = `${glyph} [${[...wanted].sort().join(', ')}]`;
    const cached = this.substituted.get(key);
    if (cached !== undefined) return cached;
    const out: number[] = [];
    this.substituted.set(key, out);
    if (!this.tables.has('GSUB')) return out;
    let budget = GSUB_BUDGET;
    try {
      const gsub = this.table('GSUB');
      const lookups = new Set<number>();
      for (const [tag, l] of this.features(gsub)) if (wanted.has(tag)) for (const li of l) lookups.add(li);
      const lookupList = (gsub + this.u16(gsub + 8)) | 0;
      const count = this.u16(lookupList);
      for (const li of [...lookups].sort((a, b) => a - b)) {
        if (li >= count) continue;
        const lookup = (lookupList + this.u16(lookupList + 2 + 2 * li)) | 0;
        const type = this.u16(lookup);
        const subtables = this.u16(lookup + 4);
        for (let s = 0; s < subtables && budget-- > 0; s++) {
          let st = (lookup + this.u16(lookup + 6 + 2 * s)) | 0;
          let t = type;
          if (t === 7) {
            t = this.u16(st + 2);
            st = (st + this.u32(st + 4)) | 0;
          }
          if (t === 1) this.single(st, glyph, out);
          else if (t === 2) this.multiple(st, glyph, out);
        }
      }
    } catch {
      // a malformed table: no substitution is evidence
    }
    return out;
  }

  // --- cmap ---------------------------------------------------------------------------------------

  private readCmap(): void {
    const cmapTable = this.table('cmap');
    const n = Math.min(this.u16(cmapTable + 2), CMAP_RECORDS);
    const budget = { left: CMAP_BUDGET }; // the face's, whatever its records
    const read = new Set<number>();
    const pairs = new Pairs();
    for (let i = 0; i < n && budget.left > 0; i++) {
      const platform = this.u16(cmapTable + 4 + 8 * i), encoding = this.u16(cmapTable + 6 + 8 * i);
      const offset = (cmapTable + this.u32(cmapTable + 8 + 8 * i)) | 0;
      // fontTools' isUnicode() and the symbol subtable, as the oracle reads them
      const unicode = platform === 0 || (platform === 3 && (encoding === 0 || encoding === 1 || encoding === 10));
      if (!unicode) continue;
      if (read.has(offset)) continue; // a subtable two records share adds nothing the first did not
      read.add(offset);
      pairs.subtable++;
      const format = this.u16(offset);
      if (format === 4) {
        this.format4(offset, pairs, budget);
      } else if (format === 12) {
        this.format12(offset, pairs, budget);
      } else if (format === 0) {
        for (let c = 0; c < 256 && budget.left-- > 0; c++) this.put(pairs, c, this.u8((offset + 6 + c) | 0));
      } else if (format === 6) {
        const first = this.u16(offset + 6), count = this.u16(offset + 8);
        for (let c = 0; c < count && budget.left-- > 0; c++) this.put(pairs, first + c, this.u16(offset + 10 + 2 * c));
      }
    }
    this.map(pairs);
  }

  /**
   * The character map from the pairs, as fontTools merges the subtables: a code takes the glyph the first subtable mapping
   * it gives (that subtable's last pair for it), and its place in the map's order is its first pair's.
   */
  private map(p: Pairs): void {
    const keys = new Float64Array(p.n);
    for (let i = 0; i < p.n; i++) keys[i] = p.code[i]! * SHIFT + i; // fewer than 2^18 pairs: CMAP_BUDGET
    keys.sort();
    let entries = 0;
    for (let k = 0; k < p.n; k++) if (k === 0 || Math.floor(keys[k]! / SHIFT) !== Math.floor(keys[k - 1]! / SHIFT)) entries++;
    this.hold(10 * entries);
    const mapped = new Int32Array(entries);
    const glyphs = new Uint16Array(entries);
    const place = new Int32Array(entries);
    let e = -1, winner = -1;
    for (let k = 0; k < p.n; k++) {
      const i = keys[k]! % SHIFT, code = Math.floor(keys[k]! / SHIFT);
      if (e < 0 || mapped[e] !== code) {
        mapped[++e] = code;
        place[e] = i;
        winner = p.sub[i]!;
        glyphs[e] = p.glyph[i]!;
      } else if (p.sub[i] === winner) {
        glyphs[e] = p.glyph[i]!;
      }
    }
    // by glyph, then place, then index: below 2^16, 2^18 and 2^18, so one exact key (docx4j's packs them in a long)
    const inverse = new Float64Array(entries);
    for (let j = 0; j < entries; j++) inverse[j] = (glyphs[j]! * SHIFT + place[j]!) * SHIFT + j;
    inverse.sort();
    const byGlyph = new Int32Array(entries);
    for (let j = 0; j < entries; j++) byGlyph[j] = inverse[j]! % SHIFT;
    this.mapped = mapped;
    this.glyphs = glyphs;
    this.byGlyph = byGlyph;
  }

  private put(pairs: Pairs, code: number, glyph: number): void {
    // a format 12 glyph is unsigned: one read negative is past numGlyphs, and dropped like any other there
    if (glyph > 0 && glyph < this.numGlyphs) pairs.add(code, glyph);
  }

  private format4(offset: number, sub: Pairs, budget: { left: number }): void {
    const segX2 = this.u16(offset + 6);
    const ends = (offset + 14) | 0, starts = (ends + segX2 + 2) | 0, deltas = (starts + segX2) | 0, ranges = (deltas + segX2) | 0;
    for (let s = 0; s < segX2 >> 1; s++) {
      const end = this.u16(ends + 2 * s), start = this.u16(starts + 2 * s), delta = this.s16(deltas + 2 * s), range = this.u16(ranges + 2 * s);
      for (let c = start; c <= end && c !== 0xffff && budget.left-- > 0; c++) {
        let g: number;
        if (range === 0) {
          g = (c + delta) & 0xffff;
        } else {
          const at = (ranges + 2 * s + range + 2 * (c - start)) | 0;
          g = this.u16(at);
          if (g !== 0) g = (g + delta) & 0xffff;
        }
        this.put(sub, c, g);
      }
    }
  }

  private format12(offset: number, sub: Pairs, budget: { left: number }): void {
    const groups = this.u32(offset + 12);
    for (let i = 0; i < groups && budget.left > 0; i++) {
      const at = (offset + 16 + Math.imul(12, i)) | 0;
      const start = this.u32(at), end = this.u32((at + 4) | 0), g = this.u32((at + 8) | 0);
      if (start < 0 || end < start) continue;
      for (let c = start; c <= end && c <= 0x10ffff && budget.left-- > 0; c++) this.put(sub, c, (g + (c - start)) | 0);
    }
  }

  // --- post ---------------------------------------------------------------------------------------

  private readPost(): string[] | undefined {
    const t = this.tables.get('post');
    if (t === undefined) return undefined;
    const post = t[0];
    if (this.u32(post) !== 0x00020000) return undefined;
    const n = this.u16(post + 32);
    const index = new Uint16Array(n);
    for (let g = 0; g < n; g++) index[g] = this.u16(post + 34 + 2 * g);
    const extra: string[] = [];
    let at = post + 34 + 2 * n;
    const end = post + t[1];
    while (at < end) {
      const len = this.u8(at);
      if (at + 1 + len > end) break;
      extra.push(this.latin1(at + 1, len));
      at += 1 + len;
    }
    this.hold(8 * this.numGlyphs);
    const out: string[] = [];
    const all = new Map<string, number>();
    for (let g = 0; g < this.numGlyphs; g++) {
      let name = '';
      if (g < n) {
        const i = index[g]!;
        if (i < 258) name = MAC_GLYPH_NAMES[i]!;
        else if (i - 258 < extra.length) name = extra[i - 258]!;
      }
      if (name === '') name = `glyph${String(g).padStart(5, '0')}`;
      // fontTools' build_psNameMapping: a name met before gets #n
      if (all.has(name)) {
        let k = all.get(name)!;
        while (all.has(`${name}#${k}`)) k++;
        all.set(name, k + 1);
        name = `${name}#${k}`;
      }
      all.set(name, 1);
      this.hold(name.length + 48);
      out.push(name);
    }
    return out;
  }

  // --- GSUB ---------------------------------------------------------------------------------------

  /** Feature tag to lookup indices, from the DFLT and latn scripts' default language systems. */
  private features(gsub: number): Map<string, number[]> {
    if (this.featureMap !== undefined) return this.featureMap;
    const out = new Map<string, number[]>();
    const scriptList = (gsub + this.u16(gsub + 4)) | 0, featureList = (gsub + this.u16(gsub + 6)) | 0;
    const scripts = this.u16(scriptList);
    for (let i = 0; i < scripts; i++) {
      const tag = this.latin1(scriptList + 2 + 6 * i, 4);
      if (tag !== 'DFLT' && tag !== 'latn') continue;
      const script = (scriptList + this.u16(scriptList + 6 + 6 * i)) | 0;
      const defaultLangSys = this.u16(script);
      if (defaultLangSys === 0) continue;
      const ls = (script + defaultLangSys) | 0;
      const count = this.u16(ls + 4);
      for (let k = 0; k < count; k++) {
        const fi = this.u16(ls + 6 + 2 * k);
        if (fi >= this.u16(featureList)) continue;
        const ftag = this.latin1(featureList + 2 + 6 * fi, 4);
        const feature = (featureList + this.u16(featureList + 6 + 6 * fi)) | 0;
        const lookups = this.u16(feature + 2);
        let l = out.get(ftag);
        if (l === undefined) out.set(ftag, l = []);
        for (let j = 0; j < lookups; j++) l.push(this.u16(feature + 4 + 2 * j));
      }
    }
    this.featureMap = out;
    return out;
  }

  /** A glyph's index in a coverage table, or -1. */
  private coverage(cov: number, glyph: number): number {
    const format = this.u16(cov);
    if (format === 1) {
      const n = this.u16(cov + 2);
      for (let i = 0; i < n; i++) if (this.u16(cov + 4 + 2 * i) === glyph) return i;
    } else if (format === 2) {
      const n = this.u16(cov + 2);
      for (let i = 0; i < n; i++) {
        const start = this.u16(cov + 4 + 6 * i), end = this.u16(cov + 6 + 6 * i), index = this.u16(cov + 8 + 6 * i);
        if (glyph >= start && glyph <= end) return index + glyph - start;
      }
    }
    return -1;
  }

  private single(st: number, glyph: number, out: number[]): void {
    const format = this.u16(st);
    const i = this.coverage((st + this.u16(st + 2)) | 0, glyph);
    if (i < 0) return;
    if (format === 1) out.push((glyph + this.s16(st + 4)) & 0xffff);
    else if (format === 2 && i < this.u16(st + 4)) out.push(this.u16(st + 6 + 2 * i));
  }

  private multiple(st: number, glyph: number, out: number[]): void {
    const i = this.coverage((st + this.u16(st + 2)) | 0, glyph);
    if (i < 0 || i >= this.u16(st + 4)) return;
    const seq = (st + this.u16(st + 6 + 2 * i)) | 0;
    const n = this.u16(seq);
    for (let k = 0; k < n; k++) out.push(this.u16(seq + 2 + 2 * k));
  }

  // --- bytes --------------------------------------------------------------------------------------

  private table(tag: string): number {
    const t = this.tables.get(tag);
    if (t === undefined) throw new FaceUnreadable(`no ${tag} table`);
    return t[0];
  }

  /** Bytes as ISO-8859-1 characters; a read past them throws, as Java's `new String(byte[], int, int, Charset)` does. */
  private latin1(at: number, length: number): string {
    if (at < 0 || at + length > this.view.byteLength) throw new RangeError('a truncated font');
    let s = '';
    for (let i = 0; i < length; i++) s += String.fromCharCode(this.view.getUint8(at + i));
    return s;
  }

  private u8(at: number): number {
    return this.view.getUint8(at);
  }

  private u16(at: number): number {
    return this.view.getUint16(at);
  }

  private s16(at: number): number {
    return this.view.getInt16(at);
  }

  private u32(at: number): number {
    return this.view.getInt32(at);
  }
}

/**
 * An embedded face's bytes as Word wrote them obfuscated (`w:embedRegular` ... with a `w:fontKey`, ECMA-376 Part 1,
 * 17.8.1), de-obfuscated in a copy, as docx4j's walk does: the key, its braces and hyphens taken out, must be 32 hex
 * digits and the face 32 bytes or more, else undefined (the face is `unreadable`); the first 32 bytes are XORed with the
 * key's bytes reversed. An absent or empty key leaves a copy of the bytes as they are. The part keeps its own bytes.
 */
export function deobfuscate(data: Uint8Array, fontKey: string | undefined): Uint8Array | undefined {
  const face = data.slice();
  if (fontKey === undefined || fontKey === '') return face;
  const hex = fontKey.split('{').join('').split('}').join('').split('-').join('');
  if (!/^[0-9A-Fa-f]{32}$/.test(hex) || face.length < 32) return undefined;
  const k = new Uint8Array(16);
  for (let i = 0; i < 16; i++) k[i] = Number.parseInt(hex.substring(2 * i, 2 * i + 2), 16);
  for (let i = 0; i < 32; i++) face[i] ^= k[15 - (i % 16)]!;
  return face;
}
