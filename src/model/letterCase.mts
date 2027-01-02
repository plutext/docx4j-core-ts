// Capital and small letters by a language, as Word 365 has them (CR-012 section 24; CR-042 sections 12 to 14): w:caps's capitals, and a field's
// \* Upper, Lower, Caps and FirstCap. Word's rounds core-ts-language, core-ts-names and core-ts-names-2 are the evidence, the last for every letter.
import { primaryLanguageOf } from './language.mjs';
import { UPPERCASE_RUNS } from './text/caseMapping.generated.mjs';

/**
 * The code point's simple uppercase mapping, by binary search over the generated runs; itself where it has none: Java's
 * `Character.toUpperCase(int)` at Unicode 15.0, with no language (the inspector's face tests read it, CR-036 section 2.6.2).
 */
export function upperOf(cp: number): number {
  let lo = 0;
  let hi = UPPERCASE_RUNS.length / 4 - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const start = UPPERCASE_RUNS[mid * 4]!;
    if (cp < start) {
      hi = mid - 1;
    } else if (cp > UPPERCASE_RUNS[mid * 4 + 1]!) {
      lo = mid + 1;
    } else {
      return (cp - start) % UPPERCASE_RUNS[mid * 4 + 3]! === 0 ? cp + UPPERCASE_RUNS[mid * 4 + 2]! : cp;
    }
  }
  return cp;
}

/** A language tag whole, in small letters. */
const tagOf = (language: string | undefined): string => (language ?? '').trim().replace(/_/g, '-').toLowerCase();

/** Whether a language's `i` and `I` are two letters, `i İ` and `ı I`: Turkish and Azeri, as Java's own casing has it. */
function dottedI(language: string | undefined): boolean {
  const primary = primaryLanguageOf(language);
  return primary === 'tr' || primary === 'az';
}

/**
 * The small letters Word leaves as they are where Unicode has a capital for them: 845 of its 1,450, in the older and rarer alphabets (Coptic, Glagolitic, Cherokee,
 * Georgian, polytonic Greek, anything past U+FFFF) and here and there in Latin, Greek and Cyrillic.
 */
const NO_CAPITAL = new RegExp('[\\u00b5\\u017f\\u023f\\u0240\\u0250-\\u0252\\u025c\\u0261\\u0265\\u0266\\u026a\\u026c\\u0271\\u0282\\u0287\\u029d\\u029e\\u0345\\u0371\\u0373\\u0377'
  + '\\u037b-\\u037d\\u03d7\\u03d9\\u03f2\\u03f3\\u03f5\\u03f8\\u03fb\\u0515-\\u052f\\u10d0-\\u10ff\\u13f8-\\u13fd\\u1c80-\\u1c8a\\u1d79\\u1d8e\\u1e9b\\u1efb-\\u1fff\\u2170-\\u217f'
  + '\\u2c30-\\u2c5f\\u2c73\\u2c81-\\u2cf3\\u2d00-\\u2d2d\\ua641-\\ua7f6\\uab53\\uab70-\\uabbf\\u{10000}-\\u{10ffff}]', 'u');

/** The capitals Word leaves as they are where Unicode has a small letter for them, alike. */
const NO_SMALL = new RegExp('[\\u0370\\u0372\\u0376\\u037f\\u03cf\\u03d8\\u03f4\\u03f7\\u03f9\\u03fa\\u03fd-\\u03ff\\u0514-\\u052e\\u10c7\\u10cd\\u13a0-\\u13f5\\u1c89-\\u1cbf\\u1e9e'
  + '\\u1efa-\\u1ffc\\u2126\\u212a\\u212b\\u2160-\\u216f\\u24b6-\\u24cf\\u2c00-\\u2c2f\\u2c6d-\\u2c70\\u2c72\\u2c7e-\\u2cf2\\ua640-\\ua7f5\\u{10000}-\\u{10ffff}]', 'u');

/** Each small Greek letter whose capital has no accent in Greek. */
const WITHOUT_ACCENT: ReadonlyMap<string, string> = new Map('άΑ έΕ ήΗ ίΙ όΟ ύΥ ώΩ'.split(' ').map(([accented, plain]) => [accented!, plain!]));

/** Whether a text is Greek for its letters: in any region, where Word has the rules of Greek for Greece alone. */
const isGreek = (language: string | undefined): boolean => primaryLanguageOf(language) === 'el';

/** One small letter as Word has its capital, in any language but for `i`'s and the accents': Unicode's, but that `ΐ` and `ΰ`, which have none, keep their dialytika. */
function capitalOf(ch: string): string {
  return ch === 'ΐ' ? 'Ϊ' : ch === 'ΰ' ? 'Ϋ' : NO_CAPITAL.test(ch) ? ch : String.fromCodePoint(upperOf(ch.codePointAt(0)!));
}

/** One capital as Word has its small letter, in any language but for `I`'s and the last sigma's: an old Georgian capital's is the modern letter. */
function smallOf(ch: string): string {
  const cp = ch.codePointAt(0)!;
  if (cp >= 0x10a0 && cp <= 0x10c5) return String.fromCodePoint(cp + 0x30);
  return ch === 'İ' ? 'i' : NO_SMALL.test(ch) ? ch : ch.toLowerCase();
}

/**
 * A text in capitals by a language, as `w:caps` shows it: each code point to its single uppercase code point, `i` to `İ` in Turkish and
 * Azeri, and in Greek a small letter without its accent (`άνοιξη` is `ΑΝΟΙΞΗ`, in any other language `ΆΝΟΙΞΗ`), where a letter that is a
 * capital already keeps it (`Άνοιξη` is `ΆΝΟΙΞΗ`). Nothing expands, so `ß` stays; but a `field`'s `\* Upper` has `SS` for it in a German
 * word, if not in Austria's, and leaves `ⓐ`. Word drops the marks of Latin letters in France's French and Greece's Greek (`école` `ECOLE`);
 * here they are kept, since the text would lose them for good (CR-042 section 13.6).
 */
export function upperCase(text: string, language: string | undefined, field = false): string {
  const dotted = dottedI(language);
  const greek = isGreek(language);
  const german = field && primaryLanguageOf(language) === 'de' && tagOf(language) !== 'de-at';
  let out = '';
  let before = '';
  for (const ch of text) {
    if (ch === 'i' && dotted) out += 'İ';
    else if (ch === 'ß') out += german && /\p{L}/u.test(before) ? 'SS' : 'ß';
    else if (field && ch >= 'ⓐ' && ch <= 'ⓩ') out += ch;
    else out += (greek ? WITHOUT_ACCENT.get(ch) : undefined) ?? capitalOf(ch);
    before = ch;
  }
  return out;
}

/**
 * A text in small letters by a language, as a field's `\* Lower` has it: each letter to its one small letter, so `İ` is `i` in every
 * language (JavaScript adds a combining dot), `I` `ı` in Turkish and Azeri, and in Greek a word's last `Σ` `ς`. Word has `σ` for that at the
 * very end of a text, a mistake that isn't copied (CR-042 section 13.6).
 */
export function lowerCase(text: string, language: string | undefined): string {
  const dotted = dottedI(language);
  const plain = isGreek(language) ? text.replace(/Σ(?!\p{L})/gu, 'ς') : text;
  let out = '';
  for (const ch of plain) out += dotted && ch === 'I' ? 'ı' : smallOf(ch);
  return out;
}

/** The letters that are two letters in one, whose capital at the head of a word is the first's alone. */
const TITLE: Readonly<Record<string, string>> = { ǆ: 'ǅ', ǅ: 'ǅ', ǉ: 'ǈ', ǈ: 'ǈ', ǌ: 'ǋ', ǋ: 'ǋ', ǳ: 'ǲ', ǲ: 'ǲ' };

/** A word with its first letter a capital, by a language, and the rest as it is: a Greek capital keeps its accent there (`Άνοιξη`). */
export function capitalised(word: string, language: string | undefined): string {
  return word.replace(/^./u, (ch) => (dottedI(language) && ch === 'i' ? 'İ' : TITLE[ch] ?? (/^[ⓐ-ⓩ]$/.test(ch) ? ch : capitalOf(ch))));
}

/** A word with its first letter a capital and the rest small: a first letter that is one already stays, `İZMİR` `İzmir` in English too. */
export function titleCase(word: string, language: string | undefined): string {
  const [first = ''] = word;
  return capitalised(first, language) + lowerCase(word, language).replace(/^./u, '');
}
