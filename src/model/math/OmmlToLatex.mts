// CR-012 phase 5b: Office math to LaTeX, a port of docx4j's `org.docx4j.model.math.OmmlToLatex` (at `4f78b9c15`), for WD
// REQ-604. It converts the constructs docx4j's converter does and throws `OmmlMathException` for any other, whose equation
// a reader then writes as its text.
import type * as math from '@docx4j/generated-objects-ts/modules/org_docx4j_math';
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type { Element } from '@docx4j/generated-objects-ts/builders/wml';
import { Docx4JException } from '../../opc/exceptions.mjs';
import { FUNCTION_NAMES, NARY, SYMBOLS } from './latexSymbols.mjs';

/** An equation holds something outside `OmmlToLatex`'s subset; a reader writes the equation as its text instead. */
export class OmmlMathException extends Docx4JException {
  constructor(message: string) {
    super(message);
    this.name = 'OmmlMathException';
  }
}

/** Each character's command, the shortest where it has several, then the first in order (`\le`, not `\leq`). */
function reverse(table: Readonly<Record<string, string>>): ReadonlyMap<string, string> {
  const out = new Map<string, string>();
  for (const [command, char] of Object.entries(table)) {
    const other = out.get(char);
    if (other === undefined || command.length < other.length || (command.length === other.length && command < other)) out.set(char, command);
  }
  return out;
}

const REVERSE_SYMBOLS = reverse(SYMBOLS);
const REVERSE_NARY = reverse(NARY);
const REVERSE_ACCENTS: ReadonlyMap<string, string> = new Map([
  ['\u0302', 'hat'], ['\u0303', 'tilde'], ['\u0305', 'bar'], ['\u20d7', 'vec'], ['\u0307', 'dot'],
  ['\u0308', 'ddot'], ['\u030c', 'check'], ['\u0306', 'breve'], ['\u0301', 'acute'], ['\u0300', 'grave'],
]);
const DELIMITERS: ReadonlyMap<string, string> = new Map([
  ['{', '\\{'], ['}', '\\}'], ['∣', '|'], ['‖', '\\|'], ['⟨', '\\langle '], ['⟩', '\\rangle '],
  ['⌊', '\\lfloor '], ['⌋', '\\rfloor '], ['⌈', '\\lceil '], ['⌉', '\\rceil '],
]);

/** Java's `Character.isLetter(char)`: a UTF-16 unit, so never half of a pair. */
const isLetter = (c: string): boolean => /^\p{L}$/u.test(c);

/** The LaTeX written so far; a space goes between a command of letters and a letter after it. */
class LatexBuilder {
  private out = '';
  private commandOpen = false;

  command(name: string): void {
    this.out += `\\${name}`;
    this.commandOpen = isLetter(name.charAt(name.length - 1));
  }
  raw(s: string): void {
    if (s === '') return;
    if (this.commandOpen && isLetter(s.charAt(0))) this.out += ' ';
    this.out += s;
    this.commandOpen = false;
  }
  toString(): string {
    return this.out;
  }
}

type Typed = { TYPE_NAME?: string };
const nameOf = (o: unknown): string | undefined => (o as Element | undefined)?.name?.localPart;
const valueOf = (o: unknown): Typed | undefined => {
  const pair = o as Partial<Element> | undefined;
  return (pair !== undefined && pair !== null && pair.name !== undefined && 'value' in pair ? pair.value : pair) as Typed | undefined;
};
const typeOf = (o: unknown): string => valueOf(o)?.TYPE_NAME ?? '';

/** By default an equation is read as Accept All leaves it: a `w:ins`'s content, not a `w:del`'s or a `w:moveFrom`'s. */
function accepted(item: unknown): boolean {
  switch (typeOf(item)) {
    case 'org_docx4j_wml.RunDel': return false;
    case 'org_docx4j_wml.CTMathRunTrackChange': return nameOf(item) !== 'del';
    case 'org_docx4j_wml.RunTrackChange': return nameOf(item) !== 'moveFrom';
    default: return true;
  }
}

/**
 * The marks with no content of their own that an equation may hold among its elements, a bookmark's, a comment's, a move's or a
 * custom XML range's start or end, a permission's, a proofing error: they add nothing (docx4j `5f1bf4945`). docx4j tests the
 * classes `CTMarkup` and `CTPerm` head; these are the ones the math content model admits.
 */
const MARKERS = new Set([
  'bookmarkStart', 'bookmarkEnd', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
  'commentRangeStart', 'commentRangeEnd', 'permStart', 'permEnd', 'proofErr',
  'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd',
  'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd', 'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd',
]);

/** The math elements a `w:ins`, `w:del`, `w:moveFrom` or `w:moveTo` holds; undefined for anything else. */
function wrapperContent(v: Typed | undefined): unknown[] | undefined {
  switch (v?.TYPE_NAME) {
    case 'org_docx4j_wml.RunIns': return (v as wml.RunIns).customXmlOrSmartTagOrSdt ?? [];
    case 'org_docx4j_wml.RunDel': return (v as wml.RunDel).customXmlOrSmartTagOrSdt ?? [];
    case 'org_docx4j_wml.RunTrackChange': return (v as wml.RunTrackChange).accOrBarOrBox ?? [];
    default: return undefined;
  }
}

const elementsOf = (arg: math.CTOMathArg | math.CTOMath | undefined): unknown[] => arg?.egoMathElements ?? [];

/** A run's properties and text, read through the `w:ins` and `w:del` inside it that `keep` lets through. */
interface RunPieces { rPr?: math.CTRPR; wmlRPr?: wml.RPr; text: string }

/**
 * Office math to LaTeX, normalised: arguments braced (`U^{3}`), the shortest command where a symbol has several (`\le`), display
 * math on one line. docx4j `OmmlToLatex`.
 */
export class OmmlToLatex {
  private keeps: (item: unknown) => boolean = accepted;

  /**
   * Which members of the equation's lists to read: each math element, each piece of a run's content, each `w:ins` or `w:del`
   * inside a run, and each one or a move's half around math elements. By default the equation after Accept All.
   */
  keep(keep: ((item: unknown) => boolean) | undefined): this {
    this.keeps = keep ?? accepted;
    return this;
  }

  /** An `m:oMath`, or throws `OmmlMathException`. */
  convertOMath(oMath: math.CTOMath): string {
    const builder = new LatexBuilder();
    this.elements(elementsOf(oMath), builder, false);
    // Java's String.trim
    return builder.toString().replace(/^[\0-\x20]+|[\0-\x20]+$/g, '');
  }

  /** All of an `m:oMathPara`'s equations, a space between two. */
  convertOMathPara(oMathPara: math.CTOMathPara): string {
    let out = '';
    for (const oMath of oMathPara.oMath ?? []) {
      if (out !== '') out += ' ';
      out += this.convertOMath(oMath);
    }
    return out;
  }

  private elements(elements: readonly unknown[], builder: LatexBuilder, inEqArr: boolean): void {
    for (const o of elements) {
      if (!this.keeps(o)) continue;
      const v = valueOf(o);
      const held = wrapperContent(v);
      if (held !== undefined) {
        this.elements(held, builder, inEqArr);
        continue;
      }
      if (MARKERS.has(nameOf(o) ?? '')) continue;
      switch (v?.TYPE_NAME) {
        case 'org_docx4j_math.CTR': this.run(v as math.CTR, builder, inEqArr); break;
        case 'org_docx4j_math.CTF': {
          const f = v as math.CTF;
          builder.command('frac');
          this.bracedArg(f.num, builder);
          this.bracedArg(f.den, builder);
          break;
        }
        case 'org_docx4j_math.CTSSub': case 'org_docx4j_math.CTSSup': case 'org_docx4j_math.CTSSubSup': {
          const s = v as Partial<math.CTSSubSup>;
          this.base(s.e, builder);
          if (v.TYPE_NAME !== 'org_docx4j_math.CTSSup') {
            builder.raw('_');
            this.bracedArg(s.sub, builder);
          }
          if (v.TYPE_NAME !== 'org_docx4j_math.CTSSub') {
            builder.raw('^');
            this.bracedArg(s.sup, builder);
          }
          break;
        }
        case 'org_docx4j_math.CTRad': this.rad(v as math.CTRad, builder); break;
        case 'org_docx4j_math.CTNary': this.nary(v as math.CTNary, builder); break;
        case 'org_docx4j_math.CTD': this.delimited(v as math.CTD, builder); break;
        case 'org_docx4j_math.CTEqArr': this.rows('aligned', v as math.CTEqArr, builder); break;
        case 'org_docx4j_math.CTM': this.matrix('matrix', v as math.CTM, builder); break;
        case 'org_docx4j_math.CTGroupChr': this.groupChr(v as math.CTGroupChr, builder); break;
        case 'org_docx4j_math.CTLimLow': {
          const limLow = v as math.CTLimLow;
          builder.command('underset');
          this.bracedArg(limLow.lim, builder);
          this.bracedArg(limLow.e, builder);
          break;
        }
        case 'org_docx4j_math.CTBorderBox':
          builder.command('boxed');
          this.bracedArg((v as math.CTBorderBox).e, builder);
          break;
        case 'org_docx4j_math.CTLimUpp': this.limUpp(v as math.CTLimUpp, builder); break;
        case 'org_docx4j_math.CTAcc': {
          const acc = v as math.CTAcc;
          const chr = acc.accPr?.chr ? acc.accPr.chr.val : '\u0302';
          const command = REVERSE_ACCENTS.get(chr);
          if (command === undefined) throw new OmmlMathException(`unsupported accent ${chr}`);
          builder.command(command);
          this.bracedArg(acc.e, builder);
          break;
        }
        case 'org_docx4j_math.CTBar': {
          const bar = v as math.CTBar;
          builder.command(bar.barPr?.pos?.val === 'top' ? 'overline' : 'underline');
          this.bracedArg(bar.e, builder);
          break;
        }
        case 'org_docx4j_math.CTOMath': this.elements(elementsOf(v as math.CTOMath), builder, inEqArr); break;
        default: throw new OmmlMathException(`unsupported OMML element ${nameOf(o) ?? v?.TYPE_NAME ?? (o as Node | undefined)?.nodeName ?? typeof o}`);
      }
    }
  }

  /** What a run holds, the view's rule applied to each piece and to what a `w:ins` or `w:del` in it holds. */
  private pieces(content: readonly unknown[] | undefined, pieces: RunPieces = { text: '' }): RunPieces {
    for (const o of content ?? []) {
      if (!this.keeps(o)) continue;
      const v = valueOf(o);
      switch (v?.TYPE_NAME) {
        case 'org_docx4j_wml.CTMathRunTrackChange': this.pieces((v as wml.CTMathRunTrackChange).rest, pieces); break;
        case 'org_docx4j_math.CTRPR': pieces.rPr ??= v as math.CTRPR; break;
        case 'org_docx4j_wml.RPr': pieces.wmlRPr ??= v as wml.RPr; break;
        case 'org_docx4j_math.CTText': pieces.text += (v as math.CTText).value ?? ''; break;
        case 'org_docx4j_wml.Text': pieces.text += (v as wml.Text).value ?? ''; break;
        default: // a break and the like is dropped
      }
    }
    return pieces;
  }

  private run(r: math.CTR, builder: LatexBuilder, inEqArr: boolean): void {
    const { rPr, wmlRPr, text } = this.pieces(r.content);
    if (text === '') return;
    const braced = (command: string): void => {
      builder.command(command);
      builder.raw(`{${escapeText(text)}}`);
    };
    if (rPr?.nor) {
      const on = (b: wml.BooleanDefaultTrue | undefined): boolean => b !== undefined && b.val !== false;
      braced(on(wmlRPr?.b) ? 'textbf' : on(wmlRPr?.i) ? 'textit' : 'text');
      return;
    }
    const scr = rPr?.scr?.val;
    if (scr !== undefined) {
      if (scr === 'script') braced('mathcal');
      else if (scr === 'double-struck') braced('mathbb');
      else if (scr === 'fraktur') braced('mathfrak');
      else throw new OmmlMathException(`unsupported m:scr ${scr}`);
      return;
    }
    switch (rPr?.sty?.val) {
      case 'p':
        if (FUNCTION_NAMES.has(text)) builder.command(text);
        else braced('mathrm');
        return;
      case 'b': braced('mathbf'); return;
      case 'i': braced('mathit'); return;
      default: this.mathChars(text, builder, inEqArr);
    }
  }

  private mathChars(s: string, builder: LatexBuilder, inEqArr: boolean): void {
    for (let i = 0; i < s.length; i++) {
      const c = s.charAt(i);
      // a combining long solidus overlay after a symbol is \not before it
      if (s.charAt(i + 1) === '\u0338') {
        builder.command('not');
        i++;
      }
      const symbol = REVERSE_SYMBOLS.get(c);
      if (symbol !== undefined) {
        builder.command(symbol);
        continue;
      }
      switch (c) {
        case '\u2032': builder.raw("'"); break;
        case '\u2009': builder.command(','); break;
        case '\u2005': builder.command(';'); break;
        case '\u2003': builder.command('quad'); break;
        case '{': case '}': case '_': case '^': case '%': case '$': case '#': builder.raw(`\\${c}`); break;
        case '&': builder.raw(inEqArr ? '&' : '\\&'); break; // in an equation array, the alignment mark
        case '\\': builder.command('backslash'); break;
        default: builder.raw(c);
      }
    }
  }

  private rad(rad: math.CTRad, builder: LatexBuilder): void {
    builder.command('sqrt');
    if (!rad.radPr?.degHide && elementsOf(rad.deg).length > 0) {
      builder.raw('[');
      this.elements(elementsOf(rad.deg), builder, false);
      builder.raw(']');
    }
    this.bracedArg(rad.e, builder);
  }

  private nary(nary: math.CTNary, builder: LatexBuilder): void {
    const pr = nary.naryPr;
    const chr = pr?.chr ? pr.chr.val : '∫';
    const command = REVERSE_NARY.get(chr);
    if (command === undefined) throw new OmmlMathException(`unsupported n-ary operator ${chr}`);
    builder.command(command);
    if (!pr?.subHide && nary.sub) {
      builder.raw('_');
      this.bracedArg(nary.sub, builder);
    }
    if (!pr?.supHide && nary.sup) {
      builder.raw('^');
      this.bracedArg(nary.sup, builder);
    }
    this.elements(elementsOf(nary.e), builder, false);
  }

  private delimited(d: math.CTD, builder: LatexBuilder): void {
    const pr = d.dPr;
    const beg = pr?.begChr ? pr.begChr.val : '(';
    const end = pr?.endChr ? pr.endChr.val : ')';
    const sep = pr?.sepChr?.val;
    const args = d.e ?? [];
    const single = sep === undefined && args.length === 1;
    const inside = single ? elementsOf(args[0]) : [];
    const only = inside.length === 1 ? valueOf(inside[0]) : undefined;
    // a lone "{" round one equation array is \begin{cases}, () or [] round one matrix \begin{pmatrix} or \begin{bmatrix}
    if (only?.TYPE_NAME === 'org_docx4j_math.CTEqArr' && beg === '{' && end === '') {
      this.rows('cases', only as math.CTEqArr, builder);
      return;
    }
    if (only?.TYPE_NAME === 'org_docx4j_math.CTM' && ((beg === '(' && end === ')') || (beg === '[' && end === ']'))) {
      this.matrix(beg === '(' ? 'pmatrix' : 'bmatrix', only as math.CTM, builder);
      return;
    }
    if (single && beg === '(' && end === ')') {
      builder.raw('(');
      this.elements(inside, builder, false);
      builder.raw(')');
      return;
    }
    builder.command('left');
    builder.raw(delimiterFor(beg));
    args.forEach((e, i) => {
      if (i > 0) {
        builder.command('middle');
        builder.raw(delimiterFor(sep ?? '∣'));
      }
      this.elements(elementsOf(e), builder, false);
    });
    builder.command('right');
    builder.raw(delimiterFor(end));
  }

  private rows(environment: string, eqArr: math.CTEqArr, builder: LatexBuilder): void {
    builder.raw(`\\begin{${environment}}`);
    (eqArr.e ?? []).forEach((row, i) => {
      if (i > 0) builder.raw(' \\\\ ');
      this.elements(elementsOf(row), builder, true);
    });
    builder.raw(`\\end{${environment}}`);
  }

  private matrix(environment: string, m: math.CTM, builder: LatexBuilder): void {
    builder.raw(`\\begin{${environment}}`);
    (m.mr ?? []).forEach((row, i) => {
      if (i > 0) builder.raw(' \\\\ ');
      (row.e ?? []).forEach((cell, j) => {
        if (j > 0) builder.raw('&');
        this.elements(elementsOf(cell), builder, false);
      });
    });
    builder.raw(`\\end{${environment}}`);
  }

  private groupChr(groupChr: math.CTGroupChr, builder: LatexBuilder): void {
    const chr = groupChr.groupChrPr?.chr ? groupChr.groupChrPr.chr.val : '⏟';
    if (chr === '⏟' || chr === '︸') builder.command('underbrace');
    else if (chr === '⏞' || chr === '︷') builder.command('overbrace');
    else throw new OmmlMathException(`unsupported group character ${chr}`);
    this.bracedArg(groupChr.e, builder);
  }

  /** Content above a base: `\xrightarrow` for a long arrow, else `\overset`. */
  private limUpp(limUpp: math.CTLimUpp, builder: LatexBuilder): void {
    const inside = elementsOf(limUpp.e);
    let baseText: string | undefined;
    if (inside.length === 1 && typeOf(inside[0]) === 'org_docx4j_math.CTR') {
      baseText = '';
      for (const o of (valueOf(inside[0]) as math.CTR).content ?? []) {
        if (typeOf(o) === 'org_docx4j_math.CTText') baseText += (valueOf(o) as math.CTText).value ?? '';
      }
    }
    if (baseText === '⟶' || baseText === '⟵') {
      builder.command(baseText === '⟶' ? 'xrightarrow' : 'xleftarrow');
      this.bracedArg(limUpp.lim, builder);
      return;
    }
    builder.command('overset');
    this.bracedArg(limUpp.lim, builder);
    this.bracedArg(limUpp.e, builder);
  }

  private bracedArg(arg: math.CTOMathArg | undefined, builder: LatexBuilder): void {
    builder.raw('{');
    this.elements(elementsOf(arg), builder, false);
    builder.raw('}');
  }

  /** A script's base: a plain run of one character, a `(...)` group and an underbrace stay bare, anything else is braced. */
  private base(arg: math.CTOMathArg | undefined, builder: LatexBuilder): void {
    const inside = elementsOf(arg);
    if (inside.length === 1) {
      const only = typeOf(inside[0]);
      if (only === 'org_docx4j_math.CTD' || only === 'org_docx4j_math.CTGroupChr') {
        this.elements(inside, builder, false);
        return;
      }
      if (only === 'org_docx4j_math.CTR' && this.keeps(inside[0])) {
        const { rPr, text } = this.pieces((valueOf(inside[0]) as math.CTR).content);
        if (rPr === undefined && text.length === 1 && !REVERSE_SYMBOLS.has(text) && !'{}_^%$#&\\'.includes(text)) {
          builder.raw(text);
          return;
        }
      }
    }
    this.bracedArg(arg, builder);
  }
}

function escapeText(s: string): string {
  return s.replace(/\\/g, '\\backslash ').replace(/[{}&%$#_^]/g, (c) => `\\${c}`);
}

function delimiterFor(chr: string | undefined): string {
  return chr === undefined || chr === '' ? '.' : DELIMITERS.get(chr) ?? chr;
}
