// Capital and small letters by a language, as Word 365 has them (CR-012 section 24; CR-042 sections 12 and 13): w:caps's capitals, and a field's
// \* Upper, Lower, Caps and FirstCap. Word's rounds core-ts-language and core-ts-names are the evidence.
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

/** A language tag as Word goes by it here: the whole tag, `el` and `el-CY` being no `el-GR`, in small letters. */
const tagOf = (language: string | undefined): string => (language ?? '').trim().replace(/_/g, '-').toLowerCase();

/** Whether a language's `i` and `I` are two letters, `i İ` and `ı I`: Turkish and Azeri, as Java's own casing has it. */
function dottedI(language: string | undefined): boolean {
  const primary = primaryLanguageOf(language);
  return primary === 'tr' || primary === 'az';
}

/**
 * The letters Word leaves as they are, whose case Unicode has: polytonic Greek, Georgian, the small Roman numerals, `ẞ`, and `µ`, `ſ` and `ꭓ`, which have
 * a capital but aren't its small letter.
 */
const UNCHANGED = /[\u1f00-\u1fff\u10a0-\u10ff\u1c90-\u1cbf\u2160-\u217f\u1e9e\u00b5\u017f\uab53]/;

/** Each small letter whose capital has no accent in Greece's Greek (`el-GR`): the Greek ones, and the Latin ones with an acute, a grave or a circumflex. */
const WITHOUT_ACCENT: ReadonlyMap<string, string> = new Map(
  'άΑ έΕ ήΗ ίΙ όΟ ύΥ ώΩ áA àA âA éE èE êE íI ìI îI óO òO ôO úU ùU ûU'.split(' ').map(([accented, plain]) => [accented!, plain!]));

/** One small letter as Word has its capital, in any language but for `i`'s and the accents': Unicode's, but that `ΐ` and `ΰ`, which have none, keep their dialytika. */
function capitalOf(ch: string): string {
  return ch === 'ΐ' ? 'Ϊ' : ch === 'ΰ' ? 'Ϋ' : UNCHANGED.test(ch) ? ch : String.fromCodePoint(upperOf(ch.codePointAt(0)!));
}

/**
 * A text in capitals by a language, as `w:caps` shows it: each code point to its single uppercase code point, `i` to `İ` in Turkish and
 * Azeri, and in Greece's Greek a small letter without its accent (`άνοιξη` is `ΑΝΟΙΞΗ`, in any other language `ΆΝΟΙΞΗ`), where a letter
 * that is a capital already keeps it (`Άνοιξη` is `ΆΝΟΙΞΗ`). Nothing expands, so `ß` stays; but a `field`'s `\* Upper` has `SS` for it in
 * German, if not in Austria's, and leaves `ⓐ`. Word drops the accents of France's French alike, by an option of its user's; here they are
 * kept, since the text would lose them for good (CR-042 section 13).
 */
export function upperCase(text: string, language: string | undefined, field = false): string {
  const dotted = dottedI(language);
  const tag = tagOf(language);
  const sharpS = field && primaryLanguageOf(language) === 'de' && tag !== 'de-at' ? 'SS' : 'ß';
  let out = '';
  for (const ch of text) {
    if (ch === 'i' && dotted) out += 'İ';
    else if (ch === 'ß') out += sharpS;
    else if (field && ch >= 'ⓐ' && ch <= 'ⓩ') out += ch;
    else out += (tag === 'el-gr' ? WITHOUT_ACCENT.get(ch) : undefined) ?? capitalOf(ch);
  }
  return out;
}

/**
 * A text in small letters by a language, as a field's `\* Lower` has it: each letter to its one small letter, so `İ` is `i` in every
 * language (JavaScript adds a combining dot), `I` `ı` in Turkish and Azeri, and in Greece's Greek a word's last `Σ` `ς`, but not after another.
 */
export function lowerCase(text: string, language: string | undefined): string {
  const dotted = dottedI(language);
  const plain = tagOf(language) === 'el-gr' ? text.replace(/(^|[^Σ])Σ(?!\p{L})/gu, '$1ς') : text;
  let out = '';
  for (const ch of plain) out += ch === 'İ' ? 'i' : dotted && ch === 'I' ? 'ı' : UNCHANGED.test(ch) ? ch : ch.toLowerCase();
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
