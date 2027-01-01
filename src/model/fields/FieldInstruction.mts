// CR-012 phase 5a: a field instruction parsed once, docx4j's org.docx4j.model.fields.FieldInstruction (its CR-067 D2).
import { trimJava } from './javaText.mjs';

export const MERGEFORMAT = 'MERGEFORMAT';

/**
 * A field instruction, parsed once: the field's name, its parameters as Word tokenises them (a quoted parameter keeps its
 * quotes, so that a switch's value is told from a switch), and accessors for the argument and the switches. The grammar is
 * ECMA-376 17.16.2: optional white space, the field name (or `=` for a formula, which needs no space after it), then
 * arguments and switches (`\x`, some with a value) separated by spaces, quotation marks grouping a parameter that holds
 * spaces. Word may split an instruction across runs; callers concatenate before parsing.
 */
export class FieldInstruction {
  private constructor(
    /** The instruction as given. */
    readonly text: string,
    /** The field's name, upper case (`DATE`, `MERGEFIELD`; `=` for a formula), or undefined. */
    readonly name: string | undefined,
    /** The text after the name, trimmed, or undefined. */
    readonly parameterText: string | undefined,
    /** The parameters as tokenised; a quoted one keeps its quotes. */
    readonly parameters: readonly string[],
  ) {}

  /** Parses an instruction; an empty or blank one has no name. */
  static parse(instr: string | undefined): FieldInstruction {
    const text = instr ?? '';
    let start = 0;
    while (start < text.length && text[start] === ' ') start++;
    if (start >= text.length) return new FieldInstruction(text, undefined, undefined, []);
    let end = start + 1;
    // a formula is "=" alone, whatever follows it; any other name ends at the first space
    if (text[start] !== '=') while (end < text.length && text[end] !== ' ') end++;
    const parameterText = end < text.length ? trimJava(text.slice(end)) : undefined;
    return new FieldInstruction(text, text.slice(start, end).toUpperCase(), parameterText, FieldInstruction.splitParameters(parameterText));
  }

  /** Word's tokenisation of the text after the field name: parameters separated by spaces, a quoted one whole with its quotes. */
  static splitParameters(text: string | undefined): string[] {
    const out: string[] = [];
    if (!text) return out;
    let start = -1;
    let quoted = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (ch === '"') {
        if (quoted) {
          out.push(text.slice(start, i + 1));
          quoted = false;
          start = -1;
        } else {
          start = i;
          quoted = true;
        }
      } else if (ch === ' ') {
        if (start > -1 && !quoted) {
          out.push(text.slice(start, i));
          start = -1;
        }
      } else if (start === -1) {
        start = i;
      }
    }
    if (start > -1) out.push(text.slice(start));
    return out;
  }

  /** The field's argument: the first parameter where it is not a switch, its quotes removed; undefined where the field has none. */
  get argument(): string | undefined {
    const first = this.parameters[0];
    return first === undefined || first.startsWith('\\') ? undefined : FieldInstruction.unquote(first);
  }

  /** Whether the switch (`\h`) is present. The match is exact, as Word's is for the letter switches. */
  hasSwitch(name: string): boolean {
    return this.parameters.includes(name);
  }

  /**
   * The value of the first occurrence of the switch, its quotes removed: undefined where the switch is absent, `''` where it
   * has no value (the next parameter is another switch, or there is none). A `\* MERGEFORMAT` is skipped in favour of a
   * later `\*` with a format, unless `mergeformat` asks for it.
   */
  switchValue(name: string, mergeformat = false): string | undefined {
    let at = this.parameters.indexOf(name);
    if (at < 0) return undefined;
    let value = this.valueAt(at + 1);
    if (value === MERGEFORMAT && !mergeformat) {
      at = this.parameters.indexOf(name, at + 1);
      value = at > -1 ? this.valueAt(at + 1) : undefined;
    }
    return value ?? '';
  }

  /** The value of every occurrence of the switch from a parameter on, in order, as `switchValue` gives one: `''` where it has none. */
  switchValues(name: string, from = 0): string[] {
    return this.parameters.flatMap((p, i) => (i >= from && p === name ? [this.valueAt(i + 1) ?? ''] : []));
  }

  /** The parameter at the index with its quotes removed, or undefined where there is none or it is a switch. */
  valueAt(index: number): string | undefined {
    const p = this.parameters[index];
    if (p === undefined) return undefined;
    const value = FieldInstruction.unquote(p);
    return value.startsWith('\\') ? undefined : value;
  }

  /** The parameter without its enclosing quotation marks, where it has them. */
  static unquote(p: string): string {
    return p.length > 1 && p.startsWith('"') && p.endsWith('"') ? p.slice(1, -1) : p;
  }

  /**
   * A nested field's result as an operand of the outer instruction (docx4j CR-067 D4): as it is, or in quotes where it is
   * empty or holds a space, a tab or a quote, so that `IF { REF greeting } = "Hello*"` compares the whole text.
   */
  static asOperand(result: string): string {
    if (result !== '' && !/[ "\t]/.test(result)) return result;
    return `"${result.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`;
  }
}
