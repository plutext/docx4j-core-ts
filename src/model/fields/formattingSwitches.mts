// CR-012 phase 5a: a field's switches applied to its value, docx4j's org.docx4j.model.fields.FormattingSwitchHelper (its
// CR-067, and CR-089's round 9 and phase 10 for a numeric picture, held there to Word's rounds cr089-p9 and -at1 to -at4).
import type { FieldInstruction } from './FieldInstruction.mjs';
import type { NumberSymbols } from './NumberSymbols.mjs';
import type { WallClock } from '../dateZone.mjs';
import { DEFAULT_LANGUAGE, primaryLanguageOf } from '../language.mjs';
import { capitalised, lowerCase, titleCase, upperCase } from '../letterCase.mjs';
import { cardinalWords, formatValue, ordinal, ordinalWords } from '../listnumbering/formats.mjs';
import { dateOfText, formatClock } from './dates.mjs';
import { numberOf } from './Formula.mjs';
import { halfEven, halfUp, isDigit, parseDoubleJava } from './javaText.mjs';

const NO_ARGUMENT = 'Error! Switch argument not specified.';

/** Word's result where a field's `\@` or `\#` comes after a `\*`, `\* MERGEFORMAT` among them. */
const PICTURE_FIRST = 'Error! Picture switch must be first formatting switch.';

/** Word's result for a number a `\*` format has no form of. */
const NO_FORM = 'Error! Number cannot be represented in specified format.';

/** What a field's switches are applied by, which a `FieldContext` is. */
export interface SwitchContext {
  readonly numberSymbols: NumberSymbols;
  /** The language its names, capitals and number words are in. */
  readonly language: string | undefined;
  /** Set to what Word shows in the field's place, where that is known to be an error message and a value is written here (WD REQ-529). */
  wordShows?: string | undefined;
}

/**
 * The field's switches applied to its value: `\@`, the names in the context's language, where the value is a date (`date`) or a text docx4j reads as one; else `\#`,
 * in the document's number symbols; then each `\*`, in that language too. Throws where a picture is one docx4j refuses, and is undefined
 * where the field keeps its stored result (`applyGeneralSwitches`).
 */
export function applyFormattingSwitches(instruction: FieldInstruction, value: string, context: SwitchContext, date?: WallClock): string | undefined {
  const { numberSymbols: symbols } = context;
  const datePicture = instruction.switchValue('\\@');
  if (datePicture === '') return NO_ARGUMENT;
  const clock = datePicture === undefined ? undefined : date ?? dateOfText(value);
  if (clock !== undefined) return applyAfterPicture(instruction, '\\@', () => formatClock(datePicture!, clock, context.language), context);
  const picture = instruction.switchValue('\\#');
  if (picture === '') return NO_ARGUMENT;
  if (picture === undefined) return applyGeneralSwitches(instruction, value, context);
  return applyAfterPicture(instruction, '\\#', () => {
    const number = numberIn(instruction, value, symbols);
    return number === undefined ? undefined : formatNumber(picture, number, symbols);
  }, context, () => value);
}

/**
 * A value as its picture, `\@` or `\#`, writes it, with the field's `\*` switches applied; `own` is the field's own value, where that is a number.
 * Where the picture comes after a `\*`, Word's error stands in the value's place, and the `\*` switches after the picture are applied to that
 * (docx4j's round caps-w1, and core-ts-names).
 */
export function applyAfterPicture(instruction: FieldInstruction, picture: '\\@' | '\\#', written: () => string | undefined, context: SwitchContext,
  own?: () => string): string | undefined {
  const [format, at] = ['\\*', picture].map((name) => instruction.parameters.indexOf(name)) as [number, number];
  const late = format >= 0 && format < at;
  const value = late ? PICTURE_FIRST : written();
  return value === undefined ? '!Syntax Error' : applyGeneralSwitches(instruction, value, context, late ? at : 0, own);
}

/** The numbers in a text, each with its sign, in the document's symbols: `€-180,000.55 EUR` holds one. */
function numbersIn(text: string, symbols: NumberSymbols): number[] {
  let plain = '';
  for (const c of text) {
    if (c === symbols.decimal) plain += '.';
    else if (!symbols.groups(c)) plain += c === '.' ? ' ' : c;
  }
  return (plain.match(/[+-]?\.\d+|[+-]?0\.\d+|[+-]?\d+(?:\.\d*)?/g) ?? []).map(Number);
}

/** A field's value as a number: a DOCPROPERTY's or MERGEFIELD's the first in its text (Word reads `€180,000.00 EUR` as one), any other's the whole text. */
function numberIn(instruction: FieldInstruction, value: string, symbols: NumberSymbols): number | undefined {
  return instruction.name === 'DOCPROPERTY' || instruction.name === 'MERGEFIELD' ? numbersIn(value, symbols)[0] : numberOf(value, symbols) ?? parseDoubleJava(value);
}

// --- the general switch, \* ---------------------------------------------------------------------------

/**
 * What a text is worth to a number format, undefined where it holds no number: Word works it out as a formula (CR-042 section 14.5). Numbers with words, commas
 * or colons between them are added, `1 February 2027` 2028 and `10:30` 40; an operator acts, `12-5` 7 and `3 * 4` 12; a number in brackets is below zero,
 * and `5%` a twentieth. A group separator counts as one before three digits alone: `1,234` is a number, `12,5` two. One divided by zero, which Word
 * wasn't asked about, holds none, so its text stays as it is.
 */
function worthOf(text: string, symbols: NumberSymbols): number | undefined {
  const chars = [...text];
  const plain = chars.map((c, i) => {
    if (c === symbols.decimal) return '.';
    if (symbols.groups(c)) return /^\d$/.test(chars[i - 1] ?? '') && /^\d{3}(?!\d)/.test(chars.slice(i + 1, i + 5).join('')) ? '' : ' ';
    return c === '.' ? ' ' : c;
  }).join('');
  // every other item is a number, the rest what stands between them
  const items = plain.split(/(\d+(?:\.\d*)?|\.\d+)/);
  let sum = 0;
  let term: number | undefined;                                        // the product so far, added once no `*` or `/` goes on with it
  for (let i = 1; i < items.length; i += 2) {
    const [gap, after] = [items[i - 1]!, items[i + 1]!];
    const signs = /[-+*/\s]*$/.exec(gap)![0];                           // `3 - -2` is 5: two of them undo each other
    const operator = /[*/]/.exec(signs)?.[0];
    const negative = signs.split('-').length % 2 === 0 || (/\(\s*$/.test(gap) && /^\s*\)/.test(after));
    const number = Number(items[i]) * (/^\s*%/.test(after) ? 0.01 : 1) * (negative ? -1 : 1);
    if (term !== undefined && operator === '*') term *= number;
    else if (term !== undefined && operator === '/') term /= number;
    else {
      sum += term ?? 0;
      term = number;
    }
  }
  const worth = sum + (term ?? NaN);
  return Number.isFinite(worth) ? worth : undefined;
}

/**
 * The field's `\*` switches alone, those from the parameter `from` on, each applied to what the one before it gave, as Word applies them:
 * `\* CardText \* Caps` is `One Hundred Twenty-One`. But a number format writes the number of `own`, the field's own value, whatever came before
 * it: `\* roman \* Arabic` is `121`, and so is `\# "0.00" \* Arabic` (docx4j's round caps-w1, and core-ts-names). Undefined where the field keeps
 * its stored result: a number in words that isn't written here (`numberFormat`). A number from 0.5 up to 1 is 1, where Word has its error, a mistake that
 * isn't copied (CR-042 section 13.6): the context is told.
 */
export function applyGeneralSwitches(instruction: FieldInstruction, value: string, context: SwitchContext, from = 0,
  own = () => value): string | undefined {
  const { numberSymbols: symbols, language } = context;
  const formats = instruction.switchValues('\\*', from);
  if (formats[0] === '') return NO_ARGUMENT;                           // a later one with no format is passed over, as docx4j does
  let out: string | undefined = value;
  let word: string | undefined;                                         // Word's error, where a number is written here
  for (const format of formats) {
    const write = numberFormat(format, language);
    if (write === undefined) {
      if (out !== undefined) out = changeCase(format, out, language);
      if (word !== undefined) word = changeCase(format, word, language);
      continue;
    }
    const number = worthOf(own(), symbols);
    if (number === undefined) continue;
    out = write(number);
    word = number >= 0.5 && number < 1 && format.toUpperCase() !== 'DOLLARTEXT' ? NO_FORM : undefined;
  }
  if (out !== undefined) context.wordShows = word;
  return out;
}

/** A `\*` switch that changes letters, in any case: `Caps`, `FirstCap`, `Upper` and `Lower`, by the language of the field's own runs. Any other changes nothing. */
function changeCase(format: string, value: string, language: string | undefined): string {
  const upper = format.toUpperCase();
  if (upper.includes('CAPS')) return caps(value, language);
  if (upper.includes('FIRSTCAP')) return firstCap(value, language);
  if (upper.includes('UPPER')) return upperCase(value, language, true);
  if (upper.includes('LOWER')) return lowerCase(value, language);
  return value;
}

/** The least and the most a format writes, beyond which Word gives an error, and how it writes a whole number. */
type WholeFormat = readonly [least: number, most: number, write: (value: number) => string];

const numerals = (numFmt: 'upperRoman' | 'upperLetter') => (value: number): string => (value === 0 ? ' ' : formatValue(numFmt, value));

/** The number formats in digits and letters, by name in capitals (Word's round core-ts-names, CR-042 section 13). */
const IN_DIGITS: Readonly<Record<string, WholeFormat>> = {
  ARABIC: [-2147483647, 2147483647, String],
  ARABICDASH: [-2147483647, 2147483647, (value) => `- ${value} -`],
  ROMAN: [0, 32767, numerals('upperRoman')],
  ALPHABETIC: [0, 780, numerals('upperLetter')],
  HEX: [0, 65535, (value) => value.toString(16).toUpperCase()],
};

/** Those in English words, each in small letters, as Word's are (CR-042 section 9.5). */
const IN_WORDS: Readonly<Record<string, WholeFormat>> = {
  CARDTEXT: [0, 999999, cardinalWords],
  ORDTEXT: [0, 999999, ordinalWords],
  ORDINAL: [-2147483647, 2147483647, ordinal],
};

/**
 * A `\*` switch that is a number format, in any case, as what it writes of a number: `CardText`, `OrdText`, `DollarText` and `Ordinal` in words, `Arabic`,
 * `ArabicDash`, `Hex`, and `Roman` and `Alphabetic`, whose first letter says which case they are in. All but `DollarText` write a whole number,
 * 2.5 as 3 and 0.5 as 1. In words in any language but English, undefined: the field keeps the result Word stored, since those words are not built
 * (CR-042 section 12).
 */
function numberFormat(format: string, language: string | undefined): ((number: number) => string | undefined) | undefined {
  const name = format.toUpperCase();
  const words = IN_WORDS[name];
  const whole = words ?? IN_DIGITS[name];
  if (whole === undefined && name !== 'DOLLARTEXT') return undefined;
  if ((words !== undefined || name === 'DOLLARTEXT') && primaryLanguageOf(language ?? DEFAULT_LANGUAGE) !== 'en') return () => undefined;
  if (whole === undefined) return dollarText;
  const [least, most, write] = whole;
  return (number) => {
    const value = Number(halfUp(number, 0));
    if (value < least || value > most) return NO_FORM;
    const text = write(value);
    return (name === 'ROMAN' || name === 'ALPHABETIC') && format[0] !== name[0] ? text.toLowerCase() : text;
  };
}

/**
 * `\* DollarText`: the whole number in words and its hundredths, `fourteen and 55/100` (ECMA-376's own example), of the amount rounded to the cent. Word
 * cuts the one and rounds the other apart, so that 14.999 is `fourteen and 00/100`, and -0.5 loses its sign: mistakes that aren't copied
 * (CR-042 section 13.6), so 14.999 is `fifteen and 00/100`, and -0.5 Word's own error for an amount below zero.
 */
function dollarText(number: number): string {
  const [whole, cents] = halfUp(number, 2).split('.') as [string, string];
  return whole.startsWith('-') || Number(whole) > 999999 ? NO_FORM : `${cardinalWords(Number(whole))} and ${cents}/100`;
}

/** A word as `\* Caps` takes one: letters and digits, with an apostrophe of any kind inside it. A hyphen, a slash or a bracket ends it. */
const WORD = /(?:(?!\u02bc)[\p{L}\p{M}\p{N}])+(?:['\u2019\u02bc](?:(?!\u02bc)[\p{L}\p{M}\p{N}])+)*/gu;

/**
 * `\* FirstCap` as Word 365 has it: the first letter of the text a capital and nothing else changed (CR-012 section 38). A digit, an apostrophe or a loose
 * accent before it stops it, `2nd` and `'usa'`, where a bracket, an opening quotation mark or a fraction doesn't: `(One)`, `‘Usa’`, `½Usa`.
 */
function firstCap(value: string, language: string | undefined): string {
  return value.replace(/['\u2019\p{L}\p{M}\p{Nd}]/u, (first) => capitalised(first, language));
}

/**
 * `\* Caps` as Word 365 has it (CR-012 section 38, CR-042 sections 13 and 14): each word's first letter a capital and its others small, but for the words
 * in capitals Word leaves alone in a text that has a small letter somewhere (`staysAsItIs`): `one TWO three` is `One TWO Three`, where `one TWO` is
 * `One Two`, and `ONE TWO` is too. A word that begins with a digit gets no capital, `12abc`, but after another word keeps one that a small letter follows: `the 12Abc`.
 */
function caps(value: string, language: string | undefined): string {
  const mixed = /\p{Ll}/u.test(value);
  return value.replace(WORD, (word, at: number) => {
    if (!mixed) return titleCase(word, language);
    if (staysAsItIs(word, at + word.length < value.length)) return word;
    const start = at === 0 ? '' : /^\p{N}+(?=\p{Lu}\p{Ll})/u.exec(word)?.[0] ?? '';
    return start + titleCase(word.slice(start.length), language);
  });
}

/**
 * Whether `\* Caps` leaves a word alone: no letter before its first apostrophe is small, and a capital after its first letter has something after it that is
 * no letter, which may be what follows the word. So `DON'T` stays wherever it is, `USA` all but at the text's end, and `O'NEIL` not there either.
 * A capital that is its only letter stays too, `1A2`; at the text's end, where nothing follows, only one that ends the word and comes after no letter:
 * `1990S`, `A12B`. docx4j's rule (`FormattingSwitchHelper.staysAsItIs`), but for that last.
 */
function staysAsItIs(word: string, followed: boolean): boolean {
  const plain = word.replace(/[\u2019\u02bc]/g, "'") + (followed ? ' ' : '');
  if (/\p{Ll}/u.test(plain.split("'", 1)[0]!)) return false;
  return /\p{L}.*\p{Lu}[^\p{L}\p{M}]/su.test(plain) || (followed ? /^[^\p{L}]*\p{Lu}[^\p{L}]*$/u : /[^\p{L}]\p{Lu}$/u).test(plain);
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
