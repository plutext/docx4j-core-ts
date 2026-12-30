// CR-012 phase 5a: the IF and COMPARE fields, docx4j's org.docx4j.model.fields.Conditional (its CR-067 phase 2, measured
// against Word 365).
import { FieldInstruction } from './FieldInstruction.mjs';
import type { FieldContext } from './FieldContext.mjs';
import { compare, numberOf } from './Formula.mjs';

const UNKNOWN_OP = 'Error! Unknown op code for conditional.';
const OPERATORS = new Set(['=', '<>', '<', '<=', '>', '>=']);

/** COMPARE: 1 or 0, Word's error text, or undefined where the field has too few operands (the cached result is kept). */
export function compareField(instruction: FieldInstruction, context: FieldContext): string | undefined {
  const r = test(instruction, context);
  if (r === undefined) return instruction.parameters.length >= 3 ? UNKNOWN_OP : undefined;
  return r ? '1' : '0';
}

/** IF: the true or false text, the error text, or undefined where the field has too few operands. */
export function ifField(instruction: FieldInstruction, context: FieldContext): string | undefined {
  const r = test(instruction, context);
  if (r === undefined) return instruction.parameters.length >= 3 ? UNKNOWN_OP : undefined;
  const text = instruction.parameters[r ? 3 : 4];
  return text === undefined || text.startsWith('\\') ? '' : FieldInstruction.unquote(text);
}

/**
 * The comparison, or undefined where there is no operator to apply. An operand in quotes is a string; a bare one a number,
 * else the text of the bookmark it names (a number if that is one), else itself. Two numbers compare as numbers; anything
 * else as strings, case-sensitive, with `*` and `?` in the right operand for `=` and `<>` only.
 */
function test(instruction: FieldInstruction, context: FieldContext): boolean | undefined {
  const [first, op, second] = instruction.parameters;
  if (first === undefined || op === undefined || second === undefined || !OPERATORS.has(op)) return undefined;
  const left = operand(first, context);
  const right = operand(second, context);
  if (typeof left === 'number' && typeof right === 'number') return compare(op, left, right);
  // a number as Java's Double.toString, in which docx4j compares one with a text
  const a = typeof left === 'number' ? doubleText(left) : left;
  const b = typeof right === 'number' ? doubleText(right) : right;
  if (op === '=') return matches(a, b);
  if (op === '<>') return !matches(a, b);
  return compare(op, a, b);
}

function operand(token: string, context: FieldContext): number | string {
  if (token.startsWith('"')) return FieldInstruction.unquote(token);
  const n = numberOf(token, context.numberSymbols);
  if (n !== undefined) return n;
  const bookmark = context.bookmark(token);
  return bookmark === undefined ? token : numberOf(bookmark, context.numberSymbols) ?? bookmark;
}

/** `Double.toString`: a point always, an exponent from ten million and below a thousandth. */
function doubleText(x: number): string {
  const size = Math.abs(x);
  if (size !== 0 && (size >= 1e7 || size < 1e-3)) {
    const [m, e] = x.toExponential().split('e') as [string, string];
    return `${m.includes('.') ? m : `${m}.0`}E${Number(e)}`;
  }
  const s = Object.is(x, -0) ? '-0' : String(x);
  return s.includes('.') ? s : `${s}.0`;
}

/** The right operand's `*` (any characters) and `?` (one character); the rest literal, case-sensitive. */
function matches(value: string, pattern: string): boolean {
  if (!/[*?]/.test(pattern)) return value === pattern;
  // greedy matching with one step back: linear in the pattern for each start, whatever a file holds
  const v = [...value];
  const p = [...pattern];
  let i = 0;
  let j = 0;
  let star = -1;
  let from = 0;
  while (i < v.length) {
    if (j < p.length && p[j] === '*') {
      star = j++;
      from = i;
    } else if (j < p.length && (p[j] === '?' || p[j] === v[i])) {
      i++;
      j++;
    } else if (star >= 0) {
      j = star + 1;
      i = ++from;
    } else {
      return false;
    }
  }
  while (p[j] === '*') j++;
  return j === p.length;
}
