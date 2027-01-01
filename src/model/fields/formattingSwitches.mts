// CR-012 phase 5a: a field's switches applied to its value, docx4j's org.docx4j.model.fields.FormattingSwitchHelper (its
// CR-067, and CR-089's round 9 and phase 10 for a numeric picture, held there to Word's rounds cr089-p9 and -at1 to -at4).
import type { FieldInstruction } from './FieldInstruction.mjs';
import type { NumberSymbols } from './NumberSymbols.mjs';
import { DEFAULT_LANGUAGE, primaryLanguageOf } from '../language.mjs';
import { capitalised, lowerCase, titleCase, upperCase } from '../letterCase.mjs';
import { cardinalWords, formatValue, ordinal, ordinalWords } from '../listnumbering/formats.mjs';
import { dateOfText, formatClock } from './dates.mjs';
import { numberOf } from './Formula.mjs';
import { halfEven, halfUp, isDigit, parseDoubleJava, parseIntJava } from './javaText.mjs';

const NO_ARGUMENT = 'Error! Switch argument not specified.';

/** Word's result where a field's `\@` comes after a `\*`. */
const PICTURE_FIRST = 'Error! Picture switch must be first formatting switch.';

/**
 * The field's switches applied to its value: `\@`, the names in `lang`, where the value is a date docx4j reads; else `\#`,
 * in the document's number symbols; then each `\*`, in `lang` too. Throws where a picture is one docx4j refuses, and is undefined
 * where the field keeps its stored result (`applyGeneralSwitches`).
 */
export function applyFormattingSwitches(instruction: FieldInstruction, value: string, symbols: NumberSymbols, lang: string | undefined): string | undefined {
  const datePicture = instruction.switchValue('\\@');
  if (datePicture === '') return NO_ARGUMENT;
  const clock = datePicture === undefined ? undefined : dateOfText(value);
  if (clock !== undefined) return applyAfterDate(instruction, () => formatClock(datePicture!, clock, lang), symbols, lang);
  const picture = instruction.switchValue('\\#');
  if (picture === '') return NO_ARGUMENT;
  if (picture !== undefined) {
    const number = numberIn(instruction, value, symbols);
    if (number === undefined) return '!Syntax Error';
    value = formatNumber(picture, number, symbols);
  }
  return applyGeneralSwitches(instruction, value, symbols, lang);
}

/**
 * A date as written, with the field's `\*` switches applied. Where its `\@` comes after a `\*`, Word's error stands in the date's place, and the
 * `\*` switches after the `\@` are applied to that (docx4j's round caps-w1).
 */
export function applyAfterDate(instruction: FieldInstruction, date: () => string, symbols: NumberSymbols, lang: string | undefined): string | undefined {
  const [format, picture] = ['\\*', '\\@'].map((name) => instruction.parameters.indexOf(name)) as [number, number];
  return format >= 0 && format < picture ? applyGeneralSwitches(instruction, PICTURE_FIRST, symbols, lang, picture)
    : applyGeneralSwitches(instruction, date(), symbols, lang);
}

/** A field's value as a number: a DOCPROPERTY's or MERGEFIELD's the first in its text (Word reads `€180,000.00 EUR` as one), any other's the whole text. */
function numberIn(instruction: FieldInstruction, value: string, symbols: NumberSymbols): number | undefined {
  if (instruction.name !== 'DOCPROPERTY' && instruction.name !== 'MERGEFIELD') return numberOf(value, symbols) ?? parseDoubleJava(value);
  let text = '';
  for (const c of value) {
    if (c === symbols.decimal) text += '.';
    else if (!symbols.groups(c)) text += c === '.' ? ' ' : c;
  }
  const m = /[+-]?\.\d+|[+-]?0\.\d+|[+-]?\d+(?:\.\d*)?/.exec(text);
  return m ? Number(m[0]) : undefined;
}

// --- the general switch, \* ---------------------------------------------------------------------------

/**
 * The field's `\*` switches alone, those from the parameter `from` on, each applied to what the one before it gave, as Word applies them:
 * `\* CardText \* Caps` is `One Hundred Twenty-One`. But a number format writes the field's own number, whatever came before it: `\* roman
 * \* Arabic` is `121` (docx4j's round caps-w1); after a `\#` picture the number is the picture's, where that is a plain whole one, as docx4j has it. Undefined where the field keeps its stored result: a number in words that isn't
 * written here (`inWords`).
 */
export function applyGeneralSwitches(instruction: FieldInstruction, value: string, symbols: NumberSymbols, language: string | undefined,
  from = 0): string | undefined {
  const formats = instruction.switchValues('\\*', from);
  if (formats[0] === '') return NO_ARGUMENT;                           // a later one with no format is passed over, as docx4j does
  const number = instruction.hasSwitch('\\#') ? parseIntJava(value) : numberOf(value, symbols);
  let out: string | undefined = value;
  for (const format of formats) {
    const write = numberFormat(format);
    if (write === undefined) {
      if (out !== undefined) out = changeCase(format, out, language);
    } else if (number !== undefined) {
      out = write(number, value, language);
    }
  }
  return out;
}

/** A `\*` switch that changes letters, in any case: `Caps`, `FirstCap`, `Upper` and `Lower`, by the language of the field's own runs. Any other changes nothing. */
function changeCase(format: string, value: string, language: string | undefined): string {
  const upper = format.toUpperCase();
  if (upper.includes('CAPS')) return caps(value, language);
  if (upper.includes('FIRSTCAP')) return firstCap(value, language);
  // Word's German capital of ß is SS in a field, and ß itself under w:caps
  if (upper.includes('UPPER')) return upperCase(primaryLanguageOf(language) === 'de' ? value.replace(/ß/g, 'SS') : value, language);
  if (upper.includes('LOWER')) return lowerCase(value, language);
  return value;
}

/** How a number format writes a number, given the value's own text for one it has no form of; undefined where the field keeps its stored result. */
type NumberWriter = (number: number, text: string, language: string | undefined) => string | undefined;

/** The most the lists' Roman numerals and letters go to, so far as Word was asked. */
const MOST: Readonly<Record<string, number>> = { ROMAN: 32766, ALPHABETIC: 780, HEX: 32766 };

/**
 * A `\*` switch that is a number format, in any case: `CardText`, `OrdText`, `DollarText` and `Ordinal` in words; `Arabic`, `Hex`, and `Roman` and
 * `Alphabetic`, whose first letter says which case they are in. A number these four have no form of, 2.5 or -1, stays as it is, as the standard
 * has it (docx4j's gives `1`).
 */
function numberFormat(format: string): NumberWriter | undefined {
  const name = format.toUpperCase();
  const words = IN_WORDS[name];
  if (words !== undefined) return (number, _text, language) => inWords(words, number, language);
  if (name === 'ARABIC') return (_number, text) => String(parseIntJava(text) ?? text);      // a grouped one stays so
  const most = MOST[name];
  if (most === undefined) return undefined;
  const small = format[0] !== name[0];
  const numFmt = name === 'HEX' ? 'hex' : name === 'ROMAN' ? small ? 'lowerRoman' : 'upperRoman' : small ? 'lowerLetter' : 'upperLetter';
  return (number, text) => (Number.isInteger(number) && number >= 1 && number <= most ? formatValue(numFmt, number) : text);
}

/** The formats that write a number in a language's own words, each in English and in small letters, as Word's are (CR-042 section 9.5). */
const IN_WORDS: Readonly<Record<string, (value: number) => string | undefined>> = {
  CARDTEXT: (value) => (Number.isInteger(value) ? cardinalWords(value) : undefined),
  ORDTEXT: (value) => (Number.isInteger(value) ? ordinalWords(value) : undefined),
  ORDINAL: (value) => (Number.isInteger(value) ? ordinal(value) : undefined),
  DOLLARTEXT: (value) => {                                             // the standard's 14.55: fourteen and 55/100
    const [whole, cents] = halfUp(value, 2).split('.') as [string, string];
    return `${cardinalWords(Number(whole))} and ${cents}/100`;
  },
};

/**
 * A number in words, in English. Undefined, so that the field keeps the result Word stored, in any other language, whose words
 * are not built (CR-042 section 12), and for a number Word wasn't asked about: one below zero, one with decimals but for `DollarText`, and a
 * million or more.
 */
function inWords(words: (value: number) => string | undefined, value: number, language: string | undefined): string | undefined {
  return primaryLanguageOf(language ?? DEFAULT_LANGUAGE) === 'en' && value >= 0 && value < 999999.995 ? words(value) : undefined;
}

/**
 * A word as `\* Caps` takes one: letters and digits, with an apostrophe inside it. A hyphen, a slash or a bracket ends it, and so does the letter that
 * looks like an apostrophe (U+02BC).
 */
const WORD = /(?:(?!\u02bc)[\p{L}\p{M}\p{N}])+(?:['\u2019](?:(?!\u02bc)[\p{L}\p{M}\p{N}])+)*/gu;

/**
 * `\* FirstCap` as Word 365 has it: the first letter of the text a capital and nothing else changed (CR-012 section 38). A digit or an apostrophe before it
 * stops it, `2nd` and `'usa'`, where a bracket or an opening quotation mark doesn't: `(One)`, `‘Usa’`.
 */
function firstCap(value: string, language: string | undefined): string {
  return value.replace(/(?!\u02bc)['\u2019\p{L}\p{M}\p{N}]/u, (first) => capitalised(first, language));
}

/**
 * `\* Caps` as Word 365 has it (CR-012 section 38): each word's first letter a capital and its others small. But in a text that has a
 * small letter anywhere, a word with none stays as it is wherever any character comes after it: `one TWO three` is `One TWO Three`,
 * `one TWO` is `One Two`, and `ONE TWO` is too. A possessive's `'S` counts as coming after: `the NASA'S` is `The NASA'S`, where `the O'NEIL` is `The O'neil`.
 */
function caps(value: string, language: string | undefined): string {
  const mixed = /\p{Ll}/u.test(value);
  return value.replace(WORD, (word, at: number) =>
    mixed && !/\p{Ll}/u.test(word) && (at + word.length < value.length || /['\u2019]S$/.test(word)) ? word : titleCase(word, language));
}

// --- the numeric picture, \# --------------------------------------------------------------------------

/**
 * A `\#` picture applied to a number as Word applies it, in the document's symbols (WD REQ-523).
 *
 * A picture of sections, `positive;negative[;zero]`, is read by the number's sign: a negative number takes the second,
 * formatted on its magnitude, zero the third where there is one. In a section the decimal symbol marks the point, a group
 * separator turns grouping by threes on, and any other character among the places is a literal at its place counted from the
 * point. Before the point each `0` is a digit and each `#` with no digit a space; after it, each `0` a digit and each `#` a
 * digit or, on a trailing zero, a space, those at the end not written. A negative number's sign, where the picture has no
 * `-` or `+` of its own, comes before its first digit. Throws for a picture docx4j refuses: two points, an `x` before the
 * point, and one with no place before the point where Word's result loses the sign or the whole part.
 */
export function formatNumber(picture: string, value: number, symbols: NumberSymbols): string {
  if (picture.split("'").length % 2 === 0) return 'Error! Picture string contains unmatched quotes.';
  const [positive, negative, zero] = sectionsOf(picture);
  if (negative === undefined) return formatSection(picture, value, symbols);
  if (value < 0) return formatSection(negative, -value, symbols);
  return formatSection(value === 0 && zero !== undefined ? zero : positive!, value, symbols);
}

/** A picture's sections, split at each `;` outside a quoted literal. */
function sectionsOf(picture: string): string[] {
  const out: string[] = [];
  let quoted = false;
  let start = 0;
  for (let i = 0; i < picture.length; i++) {
    if (picture[i] === "'") quoted = !quoted;
    else if (picture[i] === ';' && !quoted) {
      out.push(picture.slice(start, i));
      start = i + 1;
    }
  }
  out.push(picture.slice(start));
  return out;
}

/** Marks a picture's `-` or `+` in its text before or after the number: where the sign goes. */
const SIGN = '\ue000';

/** A character of a picture's number: a place (`0` or `#`), or a literal. */
interface PictureItem { readonly place?: '0' | '#'; readonly literal?: string }

function formatSection(picture: string, value: number, symbols: NumberSymbols): string {
  const negative = value < 0;
  // the number's places, outside quoted literals: the first and the last digit placeholder
  let first = -1;
  let last = -1;
  let quoted = false;
  for (let i = 0; i < picture.length; i++) {
    const c = picture[i]!;
    if (c === "'") quoted = !quoted;
    else if (!quoted && (c === '0' || c === '#' || c === 'x')) {
      if (first < 0) first = i;
      last = i;
    }
  }
  if (first < 0) return signed(literalText(picture), negative);       // no number: the section's text alone

  // the number runs from its first place to its last, with a decimal symbol or group separator next to it
  const mark = (c: string | undefined): boolean => c === symbols.decimal || symbols.groups(c);
  let start = first;
  while (start > 0 && mark(picture[start - 1])) start--;
  let end = last;
  while (end + 1 < picture.length && mark(picture[end + 1])) end++;
  const before = literalText(picture.slice(0, start));
  const after = literalText(picture.slice(end + 1));

  const whole: PictureItem[] = [];
  const fraction: PictureItem[] = [];
  let point = false;
  let grouping = '';
  quoted = false;
  for (let i = start; i <= end; i++) {
    const c = picture[i]!;
    const items = point ? fraction : whole;
    if (c === "'") quoted = !quoted;
    else if (quoted) items.push({ literal: c });
    else if (c === symbols.decimal) {
      if (point) throw new Error(`Two decimal points in ${picture}`);
      point = true;
    } else if (symbols.groups(c)) grouping ||= c;
    else if (c === 'x') {
      if (!point) throw new Error('an x before the decimal point');
      // the kind of the place before it
      fraction.push({ place: [...fraction].reverse().find((item) => item.place !== undefined)?.place ?? '#' });
    } else if (c === '0' || c === '#') items.push({ place: c });
    else items.push({ literal: c });
  }
  const fractionPlaces = fraction.filter((item) => item.place !== undefined).length;
  if (!whole.some((item) => item.place !== undefined) && (value < 0 || value >= 1)) {
    throw new Error('Word loses the sign or the whole part here, which is not written');
  }

  const [wholeDigits, fractionDigits = ''] = halfEven(Math.abs(value), fractionPlaces).split('.') as [string, string | undefined];
  const digits = wholeDigits === '0' ? '' : wholeDigits;

  // before the point, from the right: a place takes the next digit, else a 0 a zero and a # a space; a literal stands at
  // its place; the digits beyond the places go before the first
  let number = '';
  let used = 0;
  let written = 0;
  const place = (kind: '0' | '#'): void => {
    const digit = used < digits.length ? digits[digits.length - 1 - used]! : kind === '0' ? '0' : ' ';
    used++;
    if (digit !== ' ' && grouping !== '' && written > 0 && written % 3 === 0) number = grouping + number;
    number = digit + number;
    if (digit !== ' ') written++;
  };
  for (const item of [...whole].reverse()) {
    if (item.place === undefined) number = item.literal + number;
    else place(item.place);
  }
  while (used < digits.length) place('0');

  const lastNonZero = fractionDigits.replace(/0+$/, '').length - 1;
  let at = 0;
  let decimals = '';
  for (const item of fraction) {
    if (item.place === undefined) decimals += item.literal;
    else {
      decimals += item.place === '#' && at > lastNonZero ? ' ' : fractionDigits[at] ?? '0';
      at++;
    }
  }
  decimals = decimals.replace(/ +$/, '');
  if (point && (decimals !== '' || fractionPlaces === 0)) number += symbols.decimal + decimals;

  if (negative && !(before + after).includes(SIGN)) {
    // the sign before the first digit (Word: $-1,234.50)
    let digit = 0;
    while (digit < number.length && !isDigit(number[digit]) && number[digit] !== symbols.decimal) digit++;
    if (digit === number.length) digit = 0;
    number = `${number.slice(0, digit)}-${number.slice(digit)}`;
  }
  return signed(before + number + after, negative);
}

/** The first `-` or `+` of the picture a negative number's sign, the others nothing. */
function signed(text: string, negative: boolean): string {
  let done = !negative;
  return text.replace(/\ue000/g, () => {
    if (done) return '';
    done = true;
    return '-';
  });
}

/** A picture's text before or after its number: quoted literals without their quotes, `-` and `+` marked as the sign's place. */
function literalText(picture: string): string {
  let quoted = false;
  let out = '';
  for (const c of picture) {
    if (c === "'") quoted = !quoted;
    else out += !quoted && (c === '-' || c === '+') ? SIGN : c;
  }
  return out;
}
