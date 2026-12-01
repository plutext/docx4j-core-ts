// CR-036 phase 3 (section 2.6.2, D4, D12): the tests on an embedded face, docx4j's InspectWalk.mismatch and its helpers
// and InspectFace.named(), over this package's generated tables: Unicode 15.0's categories, lowercase and names
// (unicodeLetters.generated.mts, held to JDK 21 at generation), CaseMapping's uppercase, and the Adobe and Zapf Dingbats
// glyph lists (glyphNames.generated.mts). Normalisation is the runtime's (`String.prototype.normalize`), which Unicode's
// stability policy keeps 15.0's for every 15.0 character. Imported by the walk only when a package embeds a face.
import { upperOf } from './CaseMapping.mjs';
import type { InspectFace } from './InspectFace.mjs';
import { GLYPH_NAMES } from './glyphNames.generated.mjs';
import { CATEGORIES, CATEGORY_OF_RUN, CATEGORY_STARTS, LOWERCASE_RUNS, NAME_RUNS, NAME_WORDS } from './unicodeLetters.generated.mjs';

/** A code point's two-letter general category as docx4j's `category()` gives it (Java's `Character.getType`, Unicode 15.0): punctuation and symbols `P`. */
export function category(c: number): string {
  if (c < 0 || c > 0x10ffff) return 'Cn';
  let lo = 0, hi = CATEGORY_STARTS.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >>> 1;
    if (CATEGORY_STARTS[mid]! <= c) lo = mid;
    else hi = mid - 1;
  }
  return CATEGORIES[CATEGORY_OF_RUN.charCodeAt(lo) - 65]!;
}

/** Java's `Character.toLowerCase(int)` at Unicode 15.0. */
export function lowerOf(c: number): number {
  let lo = 0, hi = LOWERCASE_RUNS.length / 4 - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const start = LOWERCASE_RUNS[mid * 4]!;
    if (c < start) hi = mid - 1;
    else if (c > LOWERCASE_RUNS[mid * 4 + 1]!) lo = mid + 1;
    else return (c - start) % LOWERCASE_RUNS[mid * 4 + 3]! === 0 ? c + LOWERCASE_RUNS[mid * 4 + 2]! : c;
  }
  return c;
}

/** A letter's or digit's script, as docx4j's `script()` reads it: the first word of its Unicode name; empty for another code point. */
export function script(c: number): string {
  let lo = 0, hi = NAME_RUNS.length / 3 - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (c < NAME_RUNS[mid * 3]!) hi = mid - 1;
    else if (c > NAME_RUNS[mid * 3 + 1]!) lo = mid + 1;
    else return letterOrDigit(c) ? NAME_WORDS[NAME_RUNS[mid * 3 + 2]!]! : '';
  }
  return '';
}

/** docx4j's `isSpace`: Java's `isSpaceChar` (Zs, Zl, Zp at 15.0) or a C0 or C1 space. */
export function isSpace(c: number): boolean {
  const cat = category(c);
  return cat === 'Zs' || cat === 'Zl' || cat === 'Zp' || (c >= 0x09 && c <= 0x0d) || (c >= 0x1c && c <= 0x1f) || c === 0x85;
}

function letterOrDigit(c: number): boolean {
  const cat = category(c);
  return cat.startsWith('L') || cat === 'Nd';
}

/** A compatibility character: one NFKC changes (a presentation form, a ligature, a width variant, a superscript). */
function compatibility(c: number): boolean {
  const s = String.fromCodePoint(c);
  return s.normalize('NFKC') !== s;
}

/**
 * Pairs: a letter, and the letter it is drawn as by design. Latin: dotless i and j, kra, eth, d with stroke. Arabic (docx4j
 * CR-050 phase 7, this package's finding): yeh (U+064A) as Farsi yeh (U+06CC), kaf (U+0643) as keheh (U+06A9), teh
 * marbuta (U+0629) as ae (U+06D5, the base of heh with yeh above, U+06C0).
 */
const FOLD = '\u0131i\u0237j\u0138k\u00f0d\u0111d\u064a\u06cc\u0643\u06a9\u0629\u06d5';

/**
 * A character's base letter (docx4j `base`): its compatibility decomposition, marks, modifier letters and spaces dropped,
 * case folded (`toLowerCase(toUpperCase(x))`), and the letters a face draws as another by design folded to it: dotless i
 * and j, which `ccmp` puts under an accent; kra, eth and d with stroke, which a capitals face draws as K and D; and Arabic
 * yeh, kaf and teh marbuta, which a Persian face draws with the glyph of Farsi yeh, keheh and heh with yeh above (whose
 * base, its hamza a mark, is ae), so that text typed in either form looks alike (docx4j CR-050 phase 7).
 */
export function base(c: number): string {
  let sb = '';
  for (const ch of String.fromCodePoint(c).normalize('NFKD')) {
    const x = ch.codePointAt(0)!;
    const cat = category(x);
    if (cat === 'Mn' || cat === 'Mc' || cat === 'Me' || cat === 'Lm' || isSpace(x)) continue;
    const f = lowerOf(upperOf(x));
    const i = f <= 0xffff ? FOLD.indexOf(String.fromCharCode(f)) : -1;
    sb += i >= 0 && i % 2 === 0 ? FOLD.charAt(i + 1) : String.fromCodePoint(f);
  }
  return sb;
}

/**
 * Whether two characters are one letter for D18's tests: the same `base`, or either with no base (a mark-like letter), or
 * in different scripts (Latin A and Greek Alpha, by the first word of each character's Unicode name).
 */
export function sameLetter(c: number, d: number): boolean {
  const bc = base(c), bd = base(d);
  return bc === '' || bd === '' || bc === bd || script(c) !== script(d);
}

/** Whether `c` drawn as `d` is evidence: `d` a letter or digit, no compatibility form, and another letter. */
function evidence(c: number, d: number): boolean {
  return letterOrDigit(d) && !compatibility(d) && !sameLetter(c, d);
}

/**
 * D18's test 2 (docx4j `oddAdvance`): a letter's advance zero, or over 1.5 em; a modifier letter and a letter with no base
 * not tested, a titlecase letter's width not tested, nor (docx4j CR-050 phase 7) an Arabic letter's, which a display face
 * draws as wide as 1.7 em by design (CTraditional Arabic's teh, 3,542 units of 2,048).
 */
export function oddAdvance(c: number, adv: number, unitsPerEm: number): boolean {
  const cat = category(c);
  if (!cat.startsWith('L') || cat === 'Lm' || base(c) === '') return false;
  if (adv === 0) return true;
  return adv > 1.5 * unitsPerEm && cat !== 'Lt' && script(c) !== 'ARABIC';
}

/**
 * Whether a character drawn with a glyph that has no outline is drawn as it should be (docx4j `blankByDesign`): a space,
 * a format character, a mark, and (docx4j CR-050 phase 7) U+F020, a symbol-encoded face's space (0x20 in its (3,0)
 * subtable; blank in Symbol, Wingdings 1 to 3 and Webdings alike, where U+F0A0 is a drawn glyph).
 */
export function blankByDesign(c: number): boolean {
  const cat = category(c);
  return isSpace(c) || cat === 'Zs' || cat === 'Cf' || cat === 'Mn' || cat === 'Me' || cat === 'Mc' || c === 0xf020;
}

/**
 * Which of D18's tests finds a letter or digit drawn as another, naming what is drawn; undefined for none (docx4j
 * `mismatch`). As calibrated on the layout-fidelity corpora's embedded faces (CR-050 phase 1): a compatibility character
 * is not tested, its glyph being a variant by design; "drawn as" another character is evidence only where the two are
 * not the same letter and the other is no compatibility form; a modifier letter's advance is not tested, nor a titlecase
 * letter's width, nor (phase 7) an Arabic letter's (`oddAdvance`); a glyph name names every character the AGL gives it.
 */
export function mismatch(face: InspectFace, c: number, glyph: number, features: ReadonlySet<string>): string | undefined {
  if (!letterOrDigit(c) || compatibility(c)) return undefined;
  for (const d of face.codes(glyph)) {
    if (d === c || !evidence(c, d)) continue;
    return `its glyph is ${String.fromCodePoint(d)}'s`; // test 1: a shared glyph
  }
  const adv = face.advance(glyph);
  if (oddAdvance(c, adv, face.unitsPerEm)) {
    return `its advance is ${adv}`; // test 2: zero, or over 1.5 em
  }
  if (face.hasNames()) {
    const n = named(face.name(glyph));
    let other = n.length > 0;
    for (const v of n) other &&= v !== c && evidence(c, v);
    if (other) return `its glyph is named ${face.name(glyph)}`; // test 3
  }
  for (const out of face.substitutions(glyph, features)) {
    for (const d of face.codes(out)) {
      if (d !== c && evidence(c, d)) return `a substitution draws ${String.fromCodePoint(d)}`; // test 4
    }
  }
  return undefined;
}

// --- glyph names ------------------------------------------------------------------------------------

/** The glyph lists as xmlgraphics-commons' `Glyphs` holds them: one map of name to UTF-16 units. */
let charNames: Map<string, string> | undefined;

function charNamesToUnicode(): Map<string, string> {
  if (charNames !== undefined) return charNames;
  const m = new Map<string, string>();
  for (const line of GLYPH_NAMES.split('\n')) {
    const semicolon = line.indexOf(';');
    const units = line.substring(semicolon + 1).split(' ').map((h) => Number.parseInt(h, 16));
    m.set(line.substring(0, semicolon), String.fromCharCode(...units));
  }
  return charNames = m;
}

/** Java's `(char) Integer.parseInt(hex, 16)` for a name's four characters: a sign is allowed; undefined is its NumberFormatException. */
function hexToChar(hex: string): string | undefined {
  if (!/^[+-]?[0-9A-Fa-f]+$/.test(hex)) return undefined;
  return String.fromCharCode(Number.parseInt(hex, 16) & 0xffff);
}

/**
 * xmlgraphics-commons' `Glyphs.getUnicodeSequenceForGlyphName`, for a name docx4j has already cut at its full stop and
 * found no `_` in, so one token: the lists' entry; else `uni` and groups of four hex digits, each a UTF-16 unit, a
 * trailing partial group ignored; else `u` and exactly four; else nothing.
 */
function unicodeSequenceForGlyphName(token: string): string | undefined {
  const sequence = charNamesToUnicode().get(token);
  if (sequence !== undefined) return sequence;
  let sb = '';
  if (token.startsWith('uni')) {
    for (let pos = 3; pos + 4 <= token.length; pos += 4) {
      const ch = hexToChar(token.substring(pos, pos + 4));
      if (ch === undefined) return undefined;
      sb += ch;
    }
  } else if (token.startsWith('u')) {
    if (token.length !== 5) return undefined;
    const ch = hexToChar(token.substring(1, 5));
    if (ch === undefined) return undefined;
    sb += ch;
  }
  return sb === '' ? undefined : sb;
}

/**
 * The character a glyph name names, for D18's third test (docx4j `InspectFace.named`): the part before a full stop; a
 * list's name, a `uniXXXX` or a `uXXXX` value (xmlgraphics' reading), else docx4j's own `u` with five or six capital hex
 * digits. Empty for a name of several components (a ligature's), of several characters, or none.
 */
export function named(name: string | undefined): number[] {
  const out: number[] = [];
  if (name === undefined) return out;
  const dot = name.indexOf('.');
  const b = dot >= 0 ? name.substring(0, dot) : name;
  if (b === '' || b.includes('_')) return out;
  let u = unicodeSequenceForGlyphName(b);
  if (u === undefined && /^u[0-9A-F]{4,6}$/.test(b)) {
    const v = Number.parseInt(b.substring(1), 16);
    if (v <= 0x10ffff && !(v >= 0xd800 && v <= 0xdfff)) u = String.fromCodePoint(v);
  }
  if (u !== undefined) {
    const cps = [...u];
    if (cps.length === 1) out.push(cps[0]!.codePointAt(0)!);
  }
  return out;
}
