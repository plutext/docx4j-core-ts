// CR-012 phase 5a: the formula field `= expression`, docx4j's org.docx4j.model.fields.Formula (its CR-067 phase 2, measured
// against Word 365, and CR-089 phase 10's symbols and decimals).
import type { FieldInstruction } from './FieldInstruction.mjs';
import type { FieldContext } from './FieldContext.mjs';
import type { NumberSymbols } from './NumberSymbols.mjs';
import { applyAfterPicture, applyGeneralSwitches, formatNumber } from './formattingSwitches.mjs';
import { halfUp, isDigit, isLetter, isWhitespace, parseIntJava, trimJava } from './javaText.mjs';

/** An error Word prints as the field's result. */
class FormulaError extends Error {}

/** A cell reference, where the text model supplies no cells: the field keeps its cached result (REQ-506). */
class NoCells extends Error {}

/** The expression's value, its operands' most decimals (negative where none has any) and the group separator one used. */
interface Result { readonly value: number; readonly decimals: number; readonly grouping: string | undefined }

const FUNCTIONS = new Set(['ABS', 'AND', 'AVERAGE', 'COUNT', 'DEFINED', 'FALSE', 'IF', 'INT', 'MAX', 'MIN', 'MOD', 'NOT', 'OR', 'PRODUCT',
  'ROUND', 'SIGN', 'SUM', 'TRUE']);
const DIRECTIONS = new Set(['ABOVE', 'BELOW', 'LEFT', 'RIGHT']);

/**
 * The field's result text, or undefined where it keeps its cached result (a formula naming a table cell). In Word's default
 * format (to the most decimals among the operands, 2 where none has any, trailing zeros dropped; grouped where an operand
 * was), or through the field's `\#` picture from the unrounded value, then its `\*` switches. Word's error texts as measured,
 * and `!Invalid Character Setting` for every formula where the decimal symbol is `/`.
 */
export function evaluateFormula(instruction: FieldInstruction, context: FieldContext): string | undefined {
  const symbols = context.numberSymbols;
  if (symbols.invalid) return '!Invalid Character Setting';
  let r: Result;
  try {
    r = new Parser(expressionOf(instruction), symbols, context).parseAll();
  } catch (e) {
    if (e instanceof FormulaError) return e.message;
    if (e instanceof NoCells) return undefined;
    throw e;
  }
  const picture = instruction.switchValue('\\#');
  const own = (): string => formatDefault(r.value, r.decimals, r.grouping, symbols);
  return picture ? applyAfterPicture(instruction, '\\#', () => formatNumber(picture, r.value, symbols), symbols, context.language, own)
    : applyGeneralSwitches(instruction, own(), symbols, context.language);
}

/** The expression: the instruction's text after `=`, up to its first switch. */
function expressionOf(instruction: FieldInstruction): string {
  const text = instruction.parameterText;
  if (text === undefined) return '';
  let quoted = false;
  for (let i = 0; i < text.length - 1; i++) {
    if (text[i] === '"') quoted = !quoted;
    else if (text[i] === '\\' && !quoted && '#*@!'.includes(text[i + 1]!)) return trimJava(text.slice(0, i));
  }
  return trimJava(text);
}

/** Word's default format: to `decimals` places (2 where negative), trailing zeros dropped, grouped by threes where `grouping` is given. */
export function formatDefault(value: number, decimals: number, grouping: string | undefined, symbols: NumberSymbols): string {
  let plain = halfUp(value, decimals < 0 ? 2 : decimals);
  if (plain.includes('.')) plain = plain.replace(/\.?0+$/, '');
  const sign = plain.startsWith('-') ? '-' : '';
  const [integer, fraction] = plain.slice(sign.length).split('.') as [string, string | undefined];
  return sign + (grouping === undefined ? integer : integer.replace(/\B(?=(\d{3})+$)/g, grouping)) + (fraction ? symbols.decimal + fraction : '');
}

/**
 * The number a text holds (`5`, `-1.5`, `007`, `1,000` with a group separator before 3 or more digits), or undefined where
 * it is not one. Leading and trailing spaces ignored.
 */
export function numberOf(text: string | undefined, symbols: NumberSymbols): number | undefined {
  const t = trimJava(text ?? '');
  if (t === '') return undefined;
  const signed = t[0] === '-' || t[0] === '+';
  const scan = scanNumber(t, signed ? 1 : 0, symbols);
  if (scan === undefined || scan.end !== t.length) return undefined;
  return t[0] === '-' ? -scan.value : scan.value;
}

/** A number scanned: its value, the index after it, the group separator it used, its digits after the decimal symbol (-1 for no symbol). */
interface Scan { readonly value: number; readonly end: number; readonly grouping: string | undefined; readonly places: number }

/**
 * Scans a number, as Word reads an operand: digits, a group separator dropped where 3 or more digits follow it (so `3,4528`
 * is 34528 where `,` groups), and an optional fraction after the decimal symbol. A separator followed by fewer digits ends
 * the number, so that the parser meets it as Word does (`0,85`: `!Syntax Error, ,`; in a function's arguments, the list
 * separator). Undefined where no digit starts there.
 */
function scanNumber(s: string, from: number, symbols: NumberSymbols): Scan | undefined {
  let i = from;
  let digits = '';
  let grouping: string | undefined;
  if (isDigit(s[i])) {
    while (isDigit(s[i])) digits += s[i++];
    while (symbols.groups(s[i]) && s[i] !== symbols.decimal && isDigit(s[i + 1]) && isDigit(s[i + 2]) && isDigit(s[i + 3])) {
      grouping ??= s[i];
      i++;
      while (isDigit(s[i])) digits += s[i++];
    }
  }
  let places = -1;
  if (i < s.length && s[i] === symbols.decimal && isDigit(s[i + 1])) {
    digits += '.';
    i++;
    places = 0;
    while (isDigit(s[i])) {
      digits += s[i++];
      places++;
    }
  }
  if (digits === '') return undefined;
  if (!/^[\d.]+$/.test(digits)) throw new Error(`${digits}: not digits a number is read from`);   // another script's, as Double.parseDouble
  return { value: Number(digits), end: i, grouping, places };
}

/** `A1` as [row, column] (from 0), or undefined where the name is not a cell reference. */
function cellOf(name: string): [number, number] | undefined {
  const m = /^(\p{L}{1,2})(\p{Nd}+)$/u.exec(name);
  if (!m) return undefined;
  const row = parseIntJava(m[2]!);
  if (row === undefined) throw new Error(`${name}: no row`);
  let column = 0;
  for (const c of m[1]!) column = column * 26 + (c.toUpperCase().charCodeAt(0) - 0x41 + 1);
  return row < 1 ? undefined : [row - 1, column - 1];
}

/** A recursive-descent parser and evaluator in one pass. */
class Parser {
  private pos = 0;
  private grouping: string | undefined;
  private decimals = -1;

  constructor(private readonly s: string, private readonly symbols: NumberSymbols, private readonly context: FieldContext) {}

  parseAll(): Result {
    this.skipSpaces();
    if (this.pos >= this.s.length) throw new FormulaError('!Unexpected End of Formula');
    const value = this.comparison();
    this.skipSpaces();
    if (this.pos < this.s.length) throw new FormulaError(this.startsOperand() ? '!Missing Operator' : `!Syntax Error, ${this.token()}`);
    return { value, decimals: this.decimals, grouping: this.grouping };
  }

  private skipSpaces(): void {
    while (this.pos < this.s.length && isWhitespace(this.s[this.pos]!)) this.pos++;
  }

  private startsOperand(): boolean {
    const c = this.s[this.pos];
    return isDigit(c) || isLetter(c) || c === '_' || c === '(' || c === this.symbols.decimal;
  }

  /** The token at `pos`, for an error text; '' at the end, where docx4j's throws and the field keeps its cached result. */
  private token(): string {
    const { s } = this;
    if (this.pos >= s.length) throw new Error('no token at the end');
    let i = this.pos;
    const word = (c: string | undefined): boolean => isLetter(c) || isDigit(c) || c === '_';
    if (word(s[i])) while (word(s[i])) i++;
    else i++;
    return s.slice(this.pos, i);
  }

  /** The operator at `pos`, past spaces, taken; undefined for none of these. */
  private operator(...ops: string[]): string | undefined {
    this.skipSpaces();
    const op = ops.find((o) => this.s.startsWith(o, this.pos));
    if (op !== undefined) this.pos += op.length;
    return op;
  }

  private comparison(): number {
    let left = this.additive();
    for (;;) {
      const op = this.operator('<>', '<=', '>=', '=', '<', '>');
      if (op === undefined) return left;
      const right = this.additive();
      left = compare(op, left, right) ? 1 : 0;
    }
  }

  private additive(): number {
    let left = this.multiplicative();
    for (;;) {
      const op = this.operator('+', '-');
      if (op === undefined) return left;
      left = op === '+' ? left + this.multiplicative() : left - this.multiplicative();
    }
  }

  private multiplicative(): number {
    let left = this.power();
    for (;;) {
      const op = this.operator('*', '/');
      if (op === undefined) return left;
      const right = this.power();
      if (op === '/' && right === 0) throw new FormulaError('!Zero Divide');
      left = op === '*' ? left * right : left / right;
    }
  }

  private power(): number {
    let left = this.unary();
    while (this.operator('^') !== undefined) left = left ** this.unary();
    return left;
  }

  private unary(): number {
    const op = this.operator('-', '+');
    return op === '-' ? -this.unary() : op === '+' ? this.unary() : this.postfix();
  }

  private postfix(): number {
    let v = this.primary();
    while (this.operator('%') !== undefined) v /= 100;
    return v;
  }

  private primary(): number {
    this.skipSpaces();
    const { s } = this;
    if (this.pos >= s.length) throw new FormulaError('!Unexpected End of Formula');
    const c = s[this.pos]!;
    if (c === '(') {
      this.pos++;
      const v = this.comparison();
      this.expect(')');
      return v;
    }
    if (isDigit(c) || c === this.symbols.decimal) {
      const scan = scanNumber(s, this.pos, this.symbols);
      if (scan === undefined) throw new FormulaError(`!Syntax Error, ${this.token()}`);
      this.pos = scan.end;
      this.grouping ??= scan.grouping;
      this.decimals = Math.max(this.decimals, scan.places);
      return scan.value;
    }
    if (isLetter(c) || c === '_') {
      const name = this.token();
      this.pos += name.length;
      this.skipSpaces();
      if (s[this.pos] === '(') {
        this.pos++;
        return this.call(name.toUpperCase());
      }
      // =TRUE and =FALSE need no parentheses (measured)
      if (name.toUpperCase() === 'TRUE') return 1;
      if (name.toUpperCase() === 'FALSE') return 0;
      return this.reference(name);
    }
    throw new FormulaError(`!Syntax Error, ${this.token()}`);
  }

  private expect(c: string): void {
    this.skipSpaces();
    if (this.pos >= this.s.length) throw new FormulaError('!Unexpected End of Formula');
    if (this.s[this.pos] !== c) throw new FormulaError(`!Syntax Error, ${this.token()}`);
    this.pos++;
  }

  /** A bare name: a cell reference in a table, else a bookmark's text as a number (0 where it is none). */
  private reference(name: string): number {
    if (cellOf(name) !== undefined) throw new NoCells();
    const text = this.context.bookmark(name);
    if (text === undefined) throw new FormulaError(`!Undefined Bookmark, ${name.toUpperCase()}`);
    return numberOf(text, this.symbols) ?? 0;
  }

  /** The function's arguments, then its value. */
  private call(name: string): number {
    const args: number[] = [];
    const names: string[] = [];
    this.skipSpaces();
    const { s } = this;
    if (!FUNCTIONS.has(name)) throw new FormulaError(`!Syntax Error, ${this.pos < s.length && s[this.pos] !== ')' ? this.token() : ')'}`);
    if (s[this.pos] === ')') {
      this.pos++;
    } else {
      for (;;) {
        this.skipSpaces();
        if (name === 'DEFINED') {
          const defined = this.token();
          names.push(defined);
          this.pos += defined.length;
        } else {
          this.refuseRange();
          args.push(this.comparison());
        }
        this.skipSpaces();
        if (this.pos >= s.length) throw new FormulaError('!Unexpected End of Formula');
        if (s[this.pos] === this.symbols.list) {
          this.pos++;
          continue;
        }
        this.expect(')');
        break;
      }
    }
    return this.apply(name, args, names);
  }

  /** A direction (ABOVE, LEFT, BELOW, RIGHT) or a range `A1:B2` as an argument: cells, which the text model does not supply. */
  private refuseRange(): void {
    const { s } = this;
    if (!isLetter(s[this.pos])) return;
    const name = this.token();
    if (DIRECTIONS.has(name.toUpperCase())) throw new NoCells();
    if (cellOf(name) === undefined) return;
    const skip = (i: number): number => {
      while (i < s.length && isWhitespace(s[i]!)) i++;
      return i;
    };
    const colon = skip(this.pos + name.length);
    if (s[colon] !== ':') return;
    const from = skip(colon + 1);
    let to = from;
    while (isLetter(s[to]) || isDigit(s[to])) to++;
    if (cellOf(s.slice(from, to)) === undefined) throw new FormulaError(`!Syntax Error, ${s.slice(from, Math.max(from + 1, to))}`);
    throw new NoCells();
  }

  private apply(f: string, a: readonly number[], names: readonly string[]): number {
    const wrong = (): never => {
      throw new FormulaError('!Syntax Error, )');
    };
    const count = (n: number): readonly number[] => (a.length === n ? a : wrong());
    const some = (): readonly number[] => (a.length > 0 ? a : wrong());
    switch (f) {
      case 'ABS': return Math.abs(count(1)[0]!);
      case 'SIGN': return Math.sign(count(1)[0]!);
      case 'INT': return Math.trunc(count(1)[0]!);                   // toward zero, as measured
      case 'NOT': return count(1)[0] === 0 ? 1 : 0;
      case 'TRUE': return 1;
      case 'FALSE': return 0;
      case 'DEFINED': return names.length !== 1 ? wrong() : this.context.bookmark(names[0]!) !== undefined ? 1 : 0;
      case 'AND': return some().every((v) => v !== 0) ? 1 : 0;
      case 'OR': return some().some((v) => v !== 0) ? 1 : 0;
      case 'SUM': return a.reduce((t, v) => t + v, 0);
      case 'PRODUCT': return a.reduce((t, v) => t * v, 1);
      case 'COUNT': return a.length;
      case 'AVERAGE':
        if (a.length === 0) throw new FormulaError('!Zero Divide');
        return a.reduce((t, v) => t + v, 0) / a.length;
      case 'MAX': return some().reduce((m, v) => Math.max(m, v));
      case 'MIN': return some().reduce((m, v) => Math.min(m, v));
      case 'MOD':
        if (count(2)[1] === 0) throw new FormulaError('!Zero Divide');
        return a[0]! % a[1]!;                                          // the dividend's sign, as measured
      case 'ROUND': return Number(halfUp(count(2)[0]!, Math.floor(a[1]! + 0.5)));   // half away from zero, as measured
      default: return count(3)[0] !== 0 ? a[1]! : a[2]!;               // IF
    }
  }
}

/** A comparison operator of Word's applied. */
export function compare<T extends number | string>(op: string, a: T, b: T): boolean {
  switch (op) {
    case '=': return a === b;
    case '<>': return a !== b;
    case '<': return a < b;
    case '<=': return a <= b;
    case '>': return a > b;
    default: return a >= b;
  }
}
