// Capital and small letters by a language, as Word 365 has them (CR-012 section 24; CR-042 section 12): w:caps's capitals, and a field's
// \* Upper, Lower, Caps and FirstCap. Word's round core-ts-language is the evidence.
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

/** Whether a language's `i` and `I` are two letters, `i İ` and `ı I`: Turkish and Azeri, as Java's own casing has it. */
function dottedI(language: string | undefined): boolean {
  const primary = primaryLanguageOf(language);
  return primary === 'tr' || primary === 'az';
}

/** Greek capitals without their accent: each accented one, and the two small letters that have no capital of their own. A dialytika stays. */
const WITHOUT_ACCENT: ReadonlyMap<string, string> = new Map(
  'ΆΑ ΈΕ ΉΗ ΊΙ ΌΟ ΎΥ ΏΩ ΐΪ ΰΫ'.split(' ').map(([accented, plain]) => [accented!, plain!]));

/**
 * A text in capitals by a language, as `w:caps` shows it: each code point to its single uppercase code point, `i` to `İ` in Turkish and
 * Azeri, and in Greek without its accent (`άνοιξη` is `ΑΝΟΙΞΗ`, in any other language `ΆΝΟΙΞΗ`). Nothing expands, so `ß` stays.
 */
export function upperCase(text: string, language: string | undefined): string {
  const dotted = dottedI(language);
  const greek = primaryLanguageOf(language) === 'el';
  let out = '';
  for (const ch of text) {
    const cp = ch.codePointAt(0)!;
    const upper = String.fromCodePoint(dotted && cp === 0x69 ? 0x130 : upperOf(cp));
    out += greek ? WITHOUT_ACCENT.get(upper) ?? upper : upper;
  }
  return out;
}

/**
 * A text in small letters by a language, as a field's `\* Lower` has it: each letter to its one small letter, so `İ` is `i` in every
 * language (JavaScript adds a combining dot), `I` `ı` in Turkish and Azeri, and a Greek word's last `Σ` `ς` in Greek alone.
 */
export function lowerCase(text: string, language: string | undefined): string {
  const plain = text.replace(/İ/g, 'i');
  if (primaryLanguageOf(language) === 'el') return plain.toLowerCase();    // ECMAScript's own rule for a last sigma
  let out = '';
  const dotted = dottedI(language);
  for (const ch of plain) out += dotted && ch === 'I' ? 'ı' : ch.toLowerCase();
  return out;
}

/** A word with its first letter a capital, by a language, and the rest as it is: a Greek capital keeps its accent there (`Άνοιξη`). */
export function capitalised(word: string, language: string | undefined): string {
  return word.replace(/^./u, (ch) => String.fromCodePoint(dottedI(language) && ch === 'i' ? 0x130 : upperOf(ch.codePointAt(0)!)));
}

/** A word with its first letter a capital and the rest small: a first letter that is one already stays, `İZMİR` `İzmir` in English too. */
export function titleCase(word: string, language: string | undefined): string {
  const [first = ''] = word;
  return capitalised(first, language) + lowerCase(word, language).replace(/^./u, '');
}
