// CR-012 phase 5a: the symbols a document's numbers use, docx4j's Formula.Symbols (its CR-089 phase 10; WD REQ-523).

/**
 * The decimal symbol, group separator and list separator a document's numbers use, in a formula's operands, in a `\#`
 * picture and in a field result read as a number. Word reads them all by its machine's regional settings, and writes the
 * machine's decimal symbol and list separator into every document it saves (`w:decimalSymbol`, `w:listSeparator`): those
 * recorded symbols are taken for the machine's, never the host's locale.
 */
export class NumberSymbols {
  constructor(readonly decimal: string, readonly grouping: string, readonly list: string) {}

  static readonly DEFAULT = new NumberSymbols('.', ',', ',');

  /**
   * A document's symbols: `w:decimalSymbol` and `w:listSeparator` where each is one character, else `.`, and `,` (`;` where
   * the decimal is `,`). The group separator is the other of `.` and `,`, or `,` where the decimal symbol is neither.
   */
  static of(settings: { decimalSymbol?: { val?: string }; listSeparator?: { val?: string } } | undefined): NumberSymbols {
    const one = (s: string | undefined): string | undefined => (s !== undefined && s.length === 1 ? s : undefined);
    const decimal = one(settings?.decimalSymbol?.val) ?? '.';
    return new NumberSymbols(decimal, decimal === ',' ? '.' : ',', one(settings?.listSeparator?.val) ?? (decimal === ',' ? ';' : ','));
  }

  /** Whether the character groups digits: the group separator, and U+00A0, U+202F and U+2019 wherever typed. */
  groups(c: string | undefined): boolean {
    return c === this.grouping || c === '\u00a0' || c === '\u202f' || c === '\u2019';
  }

  /** Whether the decimal symbol is one with which Word evaluates no formula: `/`, Persian Windows' default and the division operator. */
  get invalid(): boolean {
    return this.decimal === '/';
  }
}
