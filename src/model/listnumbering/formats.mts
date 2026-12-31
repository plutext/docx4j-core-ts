// The number formats a list label is written in (docx4j `NumberFormatter` and its
// `LabelFormatter` family, CR-014 phase 1).
//
// A registry of stateless formatters keyed by `w:numFmt`, and **fail-soft**: a format with no
// formatter, or a value a formatter cannot express (Roman above 3999, a circled digit above 20,
// a letter below 1), gives the **decimal** label and one warning per format, which is what Word
// does.  The formatters themselves are not fail-soft - they throw `RangeError`, so a caller that
// wants to know a value is out of range still can - exactly as docx4j's throw
// `NumberFormatException` and `NumberFormatter` catches it.
//
// `register(numFmt, formatter)` adds or replaces one.  The formats of the other scripts are in `scriptFormats.mts`.
//
// `w:numFmt w:val="custom"` goes by its `w:format` (docx4j `CustomNumberFormats`, its CR-088 part 3; CR-001
// section 29): Word knows a format by its whole string, and draws any it doesn't know in decimal.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { log } from '../properties/log.mjs';
import { alphabet, digits, japaneseCounting, SCRIPT_FORMATS } from './scriptFormats.mjs';

/**
 * Turns a list counter into the label text of one `w:numFmt`: 3 into "iii", "C", "3rd",
 * "Three", "Third", "03", "③".  docx4j `LabelFormatter.format(int)`.
 *
 * Throws `RangeError` where the format has no label for the value; {@link formatValue}
 * substitutes the decimal label.
 */
export type LabelFormatter = (value: number) => string;

// ---------------------------------------------------------------- the formatters

/** docx4j `NumberFormatRomanAbstract`: 1 to 3999, nothing outside. */
const ROMAN: ReadonlyArray<readonly [number, string]> = [
  [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
  [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
];

function romanLower(value: number): string {
  if (value >= 4000 || value < 1) throw new RangeError('Numbers must be in range 1-3999');
  let n = value;
  let out = '';
  for (const [number, letters] of ROMAN) {
    while (n >= number) { n -= number; out += letters; }
  }
  return out;
}

/** docx4j `NumberFormatDecimalZero`: 01, 02 ... 09, 10. */
function decimalZero(value: number): string {
  return value < 10 ? `0${value}` : String(value);
}

/** docx4j `NumberFormatOrdinal`: 1st, 2nd, 3rd, 4th, 11th, 21st, 101st, 111th. */
function ordinal(value: number): string {
  return `${value}${ordinalSuffix(value)}`;
}

function ordinalSuffix(n: number): string {
  const abs = Math.abs(n);
  const lastTwo = abs % 100;
  if (lastTwo >= 11 && lastTwo <= 13) return 'th';
  switch (abs % 10) {
    case 1: return 'st';
    case 2: return 'nd';
    case 3: return 'rd';
    default: return 'th';
  }
}

const ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine',
  'ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen',
  'eighteen', 'nineteen'];
const TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
const SCALES = ['', 'thousand', 'million', 'billion'];
const ORDINAL_ONES = ['zeroth', 'first', 'second', 'third', 'fourth', 'fifth', 'sixth', 'seventh',
  'eighth', 'ninth', 'tenth', 'eleventh', 'twelfth', 'thirteenth', 'fourteenth', 'fifteenth',
  'sixteenth', 'seventeenth', 'eighteenth', 'nineteenth'];

/** docx4j `NumberFormatCardinalText.words`, in small letters: one hundred twenty-one, with no "and". */
function cardinalWords(value: number): string {
  if (value < 20) return ONES[value]!;
  let n = value;
  const groups: number[] = [];
  while (n > 0) { groups.push(n % 1000); n = Math.floor(n / 1000); }
  let out = '';
  for (let i = groups.length - 1; i >= 0; i--) {
    if (groups[i] === 0) continue;
    if (out.length > 0) out += ' ';
    out += belowThousand(groups[i]!);
    if (i > 0) out += ` ${SCALES[i]}`;
  }
  return out;
}

function belowThousand(n: number): string {
  let out = '';
  let rest = n;
  if (rest >= 100) {
    out += `${ONES[Math.floor(rest / 100)]} hundred`;
    rest %= 100;
    if (rest > 0) out += ' ';
  }
  if (rest >= 20) {
    out += TENS[Math.floor(rest / 10)];
    if (rest % 10 > 0) out += `-${ONES[rest % 10]}`;
  } else if (rest > 0) {
    out += ONES[rest];
  }
  return out;
}

const capitalised = (words: string): string => words[0]!.toUpperCase() + words.slice(1);

/**
 * docx4j `NumberFormatCardinalText`, but with Word's capital, on the first word alone: One, Twenty-one, One hundred one, where docx4j has
 * Twenty-One (CR-001 section 32). In English, whatever the paragraph's language: Word writes its words in that (CR-042 section 9.5).
 */
function cardinalText(value: number): string {
  if (value < 0) throw new RangeError(`No words for ${value}`);
  return capitalised(cardinalWords(value));
}

/** docx4j `NumberFormatOrdinalText`: the cardinal words with the last word made ordinal. */
function ordinalText(value: number): string {
  if (value < 0) throw new RangeError(`No words for ${value}`);
  const cardinal = cardinalWords(value);
  const cut = Math.max(cardinal.lastIndexOf(' '), cardinal.lastIndexOf('-'));
  const head = cut < 0 ? '' : cardinal.slice(0, cut + 1);
  return capitalised(head + ordinalWord(cardinal.slice(cut + 1)));
}

function ordinalWord(word: string): string {
  const index = ONES.indexOf(word);
  if (index >= 0) return ORDINAL_ONES[index]!;
  if (word.endsWith('y')) return `${word.slice(0, -1)}ieth`;   // twenty -> twentieth
  return `${word}th`;                                          // hundred, thousand, million
}

/** docx4j `NumberFormatChicago`: * † ‡ §, then doubled, then tripled. */
const CHICAGO_SYMBOLS = ['*', '†', '‡', '§'];

function chicago(value: number): string {
  if (value < 1) throw new RangeError(`No symbol for ${value}`);
  const symbol = CHICAGO_SYMBOLS[(value - 1) % CHICAGO_SYMBOLS.length]!;
  return symbol.repeat(Math.floor((value - 1) / CHICAGO_SYMBOLS.length) + 1);
}

const CIRCLED = ['①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧',
  '⑨', '⑩', '⑪', '⑫', '⑬', '⑭', '⑮', '⑯', '⑰',
  '⑱', '⑲', '⑳'];

/** docx4j `NumberFormatDecimalEnclosedCircle`: ① to ⑳, and nothing above. */
function decimalEnclosedCircle(value: number): string {
  if (value <= 0 || value > 20) throw new RangeError('Numbers must be in range 1-20');
  return CIRCLED[value - 1]!;
}

/**
 * docx4j `NumberFormatChineseAbstract`, with the lower or the legal (upper) characters. `zero` is the label of a count
 * of 0, which Word writes with a character of its own in the two lower formats (the round wd116, CR-001 section 31).
 */
function chinese(characters: readonly string[], units: readonly string[], bigUnits: readonly string[], zero = characters[0]!): LabelFormatter {
  const fourDigit = (num: number): string => {
    let out = '';
    let n = num;
    let unitPosition = 0;
    let lastIsZero = false;
    while (n > 0) {
      const digit = n % 10;
      if (digit !== 0) {
        out = `${characters[digit]}${units[unitPosition]}${out}`;
        lastIsZero = false;
      } else if (!lastIsZero) {
        out = `${characters[0]}${out}`;
        lastIsZero = true;
      }
      n = Math.floor(n / 10);
      unitPosition++;
    }
    // remove the trailing 零
    if (out.endsWith(characters[0]!)) out = out.slice(0, -characters[0]!.length);
    return out;
  };
  return (value: number): string => {
    if (value === 0) return zero;
    let out = '';
    let n = value;
    let bigUnitPosition = 0;
    let lastIsZero = false;
    while (n > 0) {
      const part = n % 10000;
      if (part !== 0) {
        out = `${fourDigit(part)}${bigUnitPosition > 0 ? bigUnits[bigUnitPosition] : ''}${out}`;
        lastIsZero = false;
      } else if (!lastIsZero && out.length > 0) {
        out = `${characters[0]}${out}`;
        lastIsZero = true;
      }
      n = Math.floor(n / 10000);
      bigUnitPosition++;
    }
    return out;
  };
}

const chineseLower = (zero: string): LabelFormatter => chinese(
  ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'],
  ['', '十', '百', '千'], ['', '万', '亿'], zero);
const chineseUpper = chinese(
  ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'],
  ['', '拾', '佰', '仟'], ['', '万', '亿']);

const decimal: LabelFormatter = (value) => String(value);

/**
 * docx4j `NumberFormatGreek`, Word's custom formats `α, β, γ, ...` and `Α, Β, Γ, ...`: Greek numerals, στ for 6, the thousands
 * first as a comma and their numeral; after 9999 Word starts again at α (measured).
 */
function greek(units: string, tens: string, hundreds: string): LabelFormatter {
  const [u, t, h] = [units, tens, hundreds].map((s) => ['', ...s.split(' ')]) as [string[], string[], string[]];
  return (value: number): string => {
    if (value < 1) throw new RangeError(`No Greek numeral for ${value}`);
    const n = (value - 1) % 9999 + 1;
    return (n >= 1000 ? `,${u[Math.floor(n / 1000)]}` : '') + h[Math.floor(n / 100) % 10] + t[Math.floor(n / 10) % 10] + u[n % 10];
  };
}

/** Decimal, with zeros before it to a width: 001 ... 099, 100 ... 999, 1000. */
const zeroPadded = (width: number): LabelFormatter => (value) => String(value).padStart(width, '0');

/**
 * The custom number formats (`w:numFmt w:val="custom" w:format="..."`) Word numbers, each by its whole string: the ones it was
 * seen to know (docx4j CR-088 phase 0). It draws any other, however plain (`a, b, c, ...`), in decimal. docx4j `CustomNumberFormats`.
 */
const CUSTOM: ReadonlyMap<string, LabelFormatter> = new Map([
  ['01, 02, 03, ...', zeroPadded(2)],
  ['001, 002, 003, ...', zeroPadded(3)],
  ['0001, 0002, 0003, ...', zeroPadded(4)],
  ['00001, 00002, 00003, ...', zeroPadded(5)],
  ['α, β, γ, ...', greek('α β γ δ ε στ ζ η θ', 'ι κ λ μ ν ξ ο π ϟ', 'ρ σ τ υ φ χ ψ ω ϡ')],
  ['Α, Β, Γ, ...', greek('Α Β Γ Δ Ε ΣΤ Ζ Η Θ', 'Ι Κ Λ Μ Ν Ξ Ο Π Ϟ', 'Ρ Σ Τ Υ Φ Χ Ψ Ω Ϡ')],
  // the Turkish alphabet, and the Bulgarian but for ь
  ['a, ç, ĝ, ...', alphabet('abcçdefgğhıijklmnoöprsştuüvyz', 870)],
  ['A, Ç, Ĝ, ...', alphabet('ABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZ', 870)],
  ['а, й, к, ...', alphabet('абвгдежзийклмнопрстуфхцчшщъюя', 870)],
  ['一, 二, 三, ...', japaneseCounting],
]);

/** The formatter for a custom format's `w:format`, or undefined where Word doesn't know it either. docx4j `CustomNumberFormats.get`. */
export function customFormatterFor(format: string | undefined): LabelFormatter | undefined {
  return format === undefined ? undefined : CUSTOM.get(format);
}

// ---------------------------------------------------------------- the registry

/** `w:numFmt` -> its formatter. docx4j `NumberFormatter.REGISTRY`. */
const REGISTRY = new Map<wml.NumberFormat, LabelFormatter>([
  ['decimal', decimal],
  ['decimalHalfWidth', decimal],
  ['none', () => ''],
  // TODO (docx4j's own): revisit; the code elsewhere for bullets overlaps with this numFmt stuff
  ['bullet', () => '*'],
  ['upperRoman', (v) => romanLower(v).toUpperCase()],
  ['lowerRoman', romanLower],
  ['lowerLetter', alphabet('abcdefghijklmnopqrstuvwxyz', 780)],
  ['upperLetter', alphabet('ABCDEFGHIJKLMNOPQRSTUVWXYZ')],
  ['decimalZero', decimalZero],
  ['ordinal', ordinal],
  ['cardinalText', cardinalText],
  ['ordinalText', ordinalText],
  ['hex', (v) => (v >>> 0).toString(16).toUpperCase()],
  ['chicago', chicago],
  ['numberInDash', (v) => `- ${v} -`],
  ['decimalFullWidth', digits('０１２３４５６７８９')],
  ['decimalFullWidth2', digits('０１２３４５６７８９')],
  ['thaiNumbers', digits('๐๑๒๓๔๕๖๗๘๙')],
  ['hindiNumbers', digits('०१२३४५६७८९')],
  ['russianLower', alphabet('абвгдежзиклмнопрстуфхцчшщэюя')],
  ['russianUpper', alphabet('АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЭЮЯ')],
  ['arabicAlpha', alphabet('أبتثجحخدذرزسشصضطظعغفقكلمنهوي')],
  ['chineseCountingThousand', chineseLower('〇')],
  // this one means use upper Chinese number characters
  ['chineseLegalSimplified', chineseUpper],
  // these two are the same, just to adapt to documents in Chinese
  ['decimalEnclosedCircle', decimalEnclosedCircle],
  ['decimalEnclosedCircleChinese', decimalEnclosedCircle],
  ...Object.entries(SCRIPT_FORMATS) as Array<[wml.NumberFormat, LabelFormatter]>,
]);

/** The formats warned about already: one warning per format, whatever the value or document. */
const WARNED = new Set<string>();
/** The custom formats warned about, apart, since a `w:format` can be any string: no more than a hundred. */
const CUSTOM_WARNED = new Set<string>();

/** Adds or replaces the formatter for a `w:numFmt`; `undefined` removes it. docx4j `register`. */
export function register(numFmt: wml.NumberFormat, formatter: LabelFormatter | undefined): void {
  if (formatter === undefined) REGISTRY.delete(numFmt);
  else REGISTRY.set(numFmt, formatter);
}

/** The formatter registered for a `w:numFmt`, or undefined. docx4j `NumberFormatter.get`. */
export function formatterFor(numFmt: wml.NumberFormat | undefined): LabelFormatter | undefined {
  return numFmt === undefined ? undefined : REGISTRY.get(numFmt);
}

/** Every `w:numFmt` this package can format (a test's, and a caller's, inventory). */
export function registeredFormats(): wml.NumberFormat[] {
  return [...REGISTRY.keys()];
}

/** Forgets which formats have been warned about; a test that asserts on the warning needs it. */
export function resetWarnings(): void {
  WARNED.clear();
  CUSTOM_WARNED.clear();
}

/**
 * A counter as its label. docx4j `NumberFormatter.getCurrentValueFormatted(numFmt, current, where)`.
 *
 * A `w:numFmt` of undefined is decimal; so is a format with no formatter, and a value the
 * formatter cannot express - with one warning per format naming `where` ("numId 3 ilvl 0") it
 * first happened.  Where `numFmt` is `custom` it goes by `customFormat`, the level's `w:format`: one
 * Word numbers, else decimal, with one warning for each such format.
 */
export function formatValue(numFmt: wml.NumberFormat | undefined, value: number, where?: string, customFormat?: string): string {
  if (numFmt === undefined) return String(value);
  const formatter = numFmt === 'custom' ? customFormatterFor(customFormat) : REGISTRY.get(numFmt);
  if (formatter === undefined) {
    if (numFmt === 'custom') {
      warnOnce(customFormat === undefined ? 'no w:format' : `'${customFormat}'`,
        (format) => `custom numFmt with ${format}, which Word doesn't know either; decimal labels used`, where, CUSTOM_WARNED, 100);
      return String(value);
    }
    warnOnce(numFmt, () => `no formatter for numFmt ${numFmt}; decimal labels used`, where);
    return String(value);
  }
  try {
    return formatter(value);
  } catch (e) {
    if (!(e instanceof RangeError)) throw e;
    warnOnce(numFmt, () => `numFmt ${numFmt} cannot express ${value} (${e.message}); decimal label used`, where);
    return String(value);
  }
}

function warnOnce(format: string, message: (format: string) => string, where: string | undefined, warned = WARNED, limit = Infinity): void {
  if (warned.has(format) || warned.size >= limit) return;
  warned.add(format);
  log.warn(`${message(format)}${where === undefined ? '' : ` (first at ${where})`}; not reported again for this format`);
}
