// CR-042 section 14.7: the number a text comes to where a field's number format (`\* Arabic`) or numeric picture (`\# "0.00"`) is put on it. Word works the
// text out as a formula; docx4j's org.docx4j.model.fields.TextWorth, held to the rounds core-ts-names, -names-2, -japanese-2 and docx4j's hash-w1.
import { isDate } from './dates.mjs';
import type { NumberSymbols } from './NumberSymbols.mjs';

/** A text no number can be worked out of: an operator with nothing to act on, a sum too deep, too long or not finite. */
class NoWorth extends Error {}

/** A number, an operator or a bracket; `word` is anything else, which stands between two numbers and is passed over. */
type Token = number | '+' | '-' | '*' | '/' | '^' | '%' | '(' | ')' | 'word';

const MAX_DEPTH = 50;
/** A sum of more than this is a page of text, and no number of anyone's. */
const MAX_TOKENS = 10_000;

/**
 * What a text comes to, in the document's symbols; undefined where it holds no number or is an unfinished sum, which Word leaves as it is.
 *
 * - Numbers with words, commas, colons or spaces between them are added: `due 1 February 2027` is 2028, `10:30` 40, `1 234` 235.
 * - Operators and brackets act as in a formula, `2 * (3 + 4)` 14, `50% * 4` 2, `2 ^ 3` 8, with signs before a number, `3 - -2` 5. But a number alone in
 *   brackets is below zero, `(5)`, and so `5 - (2)` is 7.
 * - A group separator is one before three digits alone: `1,234` is a number and `12,5` two. In a text with an operator one that groups nothing spoils the sum: `12 * 1,5`.
 * - A currency sign counts for nothing, `$5 - $3` 2, but for one a sign comes after, `$-5`, which is left as it is. So is a number with an exponent, `1e3`.
 * - A letter from A to Z on its own with digits right after it is a name, a cell's perhaps, and no number: `T20` in `rooms 7T20 and 8`.
 * - A text that is a date and nothing else is no sum, and is left as it is: `2027-12-08`, where Word has 2007, and `8 December 2027` (`isDate`; CR-042 section 14.8).
 */
export function worthOf(text: string, symbols: NumberSymbols): number | undefined {
  if (isDate(text)) return undefined;
  try {
    const worth = new Sum(tokensOf(text, symbols)).all();
    if (worth === undefined || !Number.isFinite(worth)) return undefined;
    return Number(worth.toPrecision(15));                               // as a decimal sum has it: 1.1 and 2.2 are 3.3
  } catch (e) {
    if (e instanceof NoWorth) return undefined;
    throw e;
  }
}

function tokensOf(text: string, symbols: NumberSymbols): Token[] {
  const tokens: Token[] = [];
  const digit = (at: number): boolean => /^\d$/.test(text[at] ?? '');
  let i = 0;
  let separated = false;                                               // a group separator between two digits that groups nothing
  while (i < text.length) {
    if (tokens.length > MAX_TOKENS) throw new NoWorth();
    const c = text[i]!;
    if (digit(i) || (c === symbols.decimal && digit(i + 1))) {
      let number = '';
      for (let point = false; i < text.length; i++) {
        const d = text[i]!;
        if (digit(i)) number += d;
        else if (d === symbols.decimal && !point) {
          point = true;
          number += '.';
        } else if (point || !symbols.groups(d) || !digit(i + 1) || !digit(i + 2) || !digit(i + 3) || digit(i + 4)) break;
      }
      if (/^[eE]\d/.test(text.slice(i, i + 2))) throw new NoWorth();
      separated ||= symbols.groups(text[i]) && digit(i + 1);
      tokens.push(Number(number));
      continue;
    }
    const last = tokens[tokens.length - 1];
    if ('+-*/^%()'.includes(c)) tokens.push(c as Token);
    else if (/\p{Sc}/u.test(c)) {
      if (typeof last !== 'number' && /^\s*[-+]/.test(text.slice(i + 1, i + 20))) throw new NoWorth();
    } else if (last !== 'word' && !/\s/.test(c)) tokens.push('word');
    i++;
    if (/^[A-Za-z]$/.test(c) && !/^\p{L}$/u.test(text[i - 2] ?? '')) while (digit(i)) i++;   // a name, `T20`
  }
  if (separated && tokens.some((t) => typeof t === 'string' && '+-*/^'.includes(t))) throw new NoWorth();
  return tokens;
}

/** The sum, docx4j's reading of it: a term at a time, each added to the one before. */
class Sum {
  private at = 0;

  constructor(private readonly tokens: readonly Token[]) {}

  private get token(): Token | undefined {
    return this.tokens[this.at];
  }

  all(): number | undefined {
    return this.sum(0);
  }

  /** To the bracket that ends it, or the end; undefined where it holds no number. */
  private sum(depth: number): number | undefined {
    if (depth > MAX_DEPTH) throw new NoWorth();
    let sum: number | undefined;
    for (let token = this.token; token !== undefined; token = this.token) {
      if (token === ')' && depth > 0) return sum;
      if (typeof token === 'string' && ')*/^%'.includes(token) || token === 'word') {
        this.at++;                                                     // nothing for it to act on
        continue;
      }
      const term = this.product(depth);
      if (term !== undefined) sum = (sum ?? 0) + term;
    }
    return sum;
  }

  private product(depth: number): number | undefined {
    let product = this.power(depth);
    while (product !== undefined && (this.token === '*' || this.token === '/') && this.tokens[this.at + 1] !== 'word') {
      const times = this.token === '*';
      this.at++;
      const by = operand(this.power(depth));
      if (!times && by === 0) throw new NoWorth();
      product = times ? product * by : product / by;
    }
    return product;
  }

  private power(depth: number): number | undefined {
    let power = this.signed(depth);
    while (power !== undefined && this.token === '^' && this.tokens[this.at + 1] !== 'word') {
      this.at++;
      power **= operand(this.signed(depth));
    }
    return power;
  }

  /** A number, or a sum in brackets, with its signs; undefined where its signs are a word's, or its brackets hold no number. */
  private signed(depth: number): number | undefined {
    let negative = false;
    for (; this.token === '-' || this.token === '+'; this.at++) negative = negative !== (this.token === '-');
    const token = this.token;
    let value: number | undefined;
    if (typeof token === 'number') {
      value = token;
      this.at++;
    } else if (token === '(') {
      const inside = this.tokens[this.at + 1];
      if (typeof inside === 'number' && this.tokens[this.at + 2] === ')') {
        value = -inside;
        this.at += 3;
      } else {
        this.at++;
        value = this.sum(depth + 1);
        if (this.token === ')') this.at++;
      }
    } else if (token === 'word' || token === ')') return undefined;
    else throw new NoWorth();                                          // an operator with nothing after it, or another
    if (value === undefined) return undefined;
    for (; this.token === '%'; this.at++) value /= 100;
    return negative ? -value : value;
  }
}

function operand(value: number | undefined): number {
  if (value === undefined) throw new NoWorth();
  return value;
}
