// CR-036 phase 2: the per-attribute check of docx4j CR-066 D6 (`value.out_of_range`, its section 10; docx4j's
// InspectRanges): an integer attribute whose value is outside the width Word stores it in, with the value Word reads
// instead. The widths are docx4j's word-integer-storage.tsv (`wordIntegerStorage.generated.mts`), which the suite's oracle
// reads as well, so the inspection and the oracle share one table; test/inspect-ranges.test.mjs holds each row to the
// objects package's WORD_INTEGER_STORAGE, the setters' and the load's warnings' table (CR-017), so the two can't drift.
// A value is read as written, however long, as docx4j's BigInteger reads it: kept as its digits, its residues taken from
// them (every bound is under 2^32, so a value of more than 15 digits is outside every range).
import { W } from './InspectXml.mjs';
import { WORD_INTEGER_STORAGE_ROWS } from './wordIntegerStorage.generated.mjs';

/** A value as Word reads it: its sign and its digits, without leading zeros. */
export interface InspectValue {
  readonly negative: boolean;
  readonly digits: string;
}

/** The value's residue modulo `m` (at most 2^32), never negative (BigInteger.mod). */
function mod(v: InspectValue, m: number): number {
  let r = 0;
  for (let i = 0; i < v.digits.length; i++) r = (r * 10 + (v.digits.charCodeAt(i) - 48)) % m;
  return v.negative && r !== 0 ? m - r : r;
}

/** The value as a number, exact for 15 digits or fewer; undefined past them. */
function exact(v: InspectValue): number | undefined {
  if (v.digits.length > 15) return undefined;
  const n = Number(v.digits);
  return v.negative ? -n : n;
}

function negate(v: InspectValue): InspectValue {
  return { negative: !v.negative && v.digits !== '0', digits: v.digits };
}

/** One row of the table. */
export class InspectRangeRule {
  readonly element: string;
  readonly attribute: string;
  /** The context attribute that selects the row, or undefined for any. */
  readonly contextName: string | undefined;
  /** The context attribute's values that select the row; an empty string for absent. */
  readonly contextValues: ReadonlySet<string> | undefined;
  readonly storage: string;
  readonly range: string;
  readonly lo: number | undefined;
  readonly hi: number | undefined;

  constructor(cols: readonly string[]) {
    this.element = cols[0]!;
    this.attribute = cols[1]!;
    const ctx = cols[2]!;
    if (ctx === '') {
      this.contextName = undefined;
      this.contextValues = undefined;
    } else {
      const eq = ctx.indexOf('=');
      this.contextName = ctx.substring(0, eq);
      this.contextValues = new Set(ctx.substring(eq + 1).split('|'));
    }
    this.storage = cols[3]!;
    this.range = cols[4]!;
    if (this.range === '') {
      this.lo = this.hi = undefined;
    } else {
      const dots = this.range.indexOf('..');
      this.lo = Number(this.range.substring(0, dots));
      this.hi = Number(this.range.substring(dots + 2));
    }
  }

  matches(e: Element): boolean {
    if (this.contextName === undefined) return true;
    const v = e.hasAttributeNS(W, this.contextName) ? e.getAttributeNS(W, this.contextName) ?? '' : '';
    return this.contextValues!.has(v);
  }

  /** Whether a value is within the row's range. */
  within(v: InspectValue): boolean {
    const n = exact(v);
    return n !== undefined && n >= this.lo! && n <= this.hi!;
  }
}

const RULES: ReadonlyMap<string, readonly InspectRangeRule[]> = (() => {
  const rules = new Map<string, InspectRangeRule[]>();
  for (const cols of WORD_INTEGER_STORAGE_ROWS) {
    const rule = new InspectRangeRule(cols);
    const key = `${rule.element}/${rule.attribute}`;
    const list = rules.get(key);
    if (list === undefined) rules.set(key, [rule]);
    else list.push(rule);
  }
  return rules;
})();

/** Word's lexical form (docx4j CR-065): an optional sign, digits, an optional fraction; a bare sign or dot reads 0. Java's `\s`. */
const LEXICAL = /^[ \t\n\x0B\f\r]*([+-]?)(\d*)(?:\.\d*)?[ \t\n\x0B\f\r]*$/;
const K16 = 65536, K15 = 32768, K32 = 4294967296, K31 = 2147483648;

/** `InspectRanges`: the kind, the rows and the check. */
export const InspectRanges = Object.freeze({
  KIND: 'value.out_of_range',

  /** The rows, for the tests: `element/attribute` to its rules in the table's order. */
  rules(): ReadonlyMap<string, readonly InspectRangeRule[]> {
    return RULES;
  },

  /**
   * Every out-of-range attribute under a root, in document order, each as the element and the finding's summary
   * (`attribute=w:ind/@w:left; value=7205001; storage=int16; range=-32768..32767; word_reads=-3959`).
   */
  findings(root: Element | undefined): [Element, string][] {
    const out: [Element, string][] = [];
    if (root === undefined) return out;
    const stack: Element[] = [root];
    while (stack.length > 0) {
      const e = stack.pop()!;
      if (e.namespaceURI === W) check(e, out);
      const kids: Element[] = [];
      for (let n = e.firstChild; n !== null; n = n.nextSibling) if (n.nodeType === 1) kids.push(n as Element);
      for (let i = kids.length - 1; i >= 0; i--) stack.push(kids[i]!);
    }
    return out;
  },

  /** The summary for an attribute's value on its element, or undefined where it is within Word's range or not checked. */
  summary(element: string, attribute: string, e: Element, text: string): string | undefined {
    const rules = RULES.get(`${element}/${attribute}`);
    if (rules === undefined) return undefined;
    const rule = rules.find((r) => r.matches(e));
    if (rule === undefined || rule.storage === 'ignored') return undefined;
    const v = parse(text);
    if (v === undefined || rule.within(v)) return undefined;
    let sb = `attribute=w:${element}/@w:${attribute}`;
    // the key's deciding sibling (type, lineRule, hRule), named by any of its rows, where the element has it
    const deciding = rules.find((r) => r.contextName !== undefined);
    if (deciding !== undefined && e.hasAttributeNS(W, deciding.contextName!)) {
      sb += `; ${deciding.contextName}=${e.getAttributeNS(W, deciding.contextName!)}`;
    }
    return `${sb}; value=${javaTrim(text)}; storage=${storage(rule.storage)}; range=${rule.range}; word_reads=${reading(rule, v)}`;
  },

  parse,
  storage,
  reading,
});

/** Word's lexical reading (CR-065): undefined for a form Word refuses (the attribute is dropped). */
function parse(text: string | undefined): InspectValue | undefined {
  if (text === undefined) return undefined;
  const m = LEXICAL.exec(text);
  if (m === null) return undefined;
  const digits = m[2]!.replace(/^0+/, '') || '0';
  return { negative: m[1] === '-' && digits !== '0', digits };
}

/** Java's `String.trim()`: every character up to U+0020 at either end. */
function javaTrim(s: string): string {
  let a = 0, b = s.length;
  while (a < b && s.charCodeAt(a) <= 0x20) a++;
  while (b > a && s.charCodeAt(b - 1) <= 0x20) b--;
  return s.substring(a, b);
}

function check(e: Element, out: [Element, string][]): void {
  const local = e.localName ?? '';
  const atts = e.attributes;
  for (let i = 0; i < atts.length; i++) {
    const a = atts.item(i)!;
    if (a.namespaceURI !== W) continue;
    const summary = InspectRanges.summary(local, a.localName ?? '', e, a.value ?? '');
    if (summary !== undefined) out.push([e, summary]);
  }
}

/** The storage in the ports' shared vocabulary. */
function storage(s: string): string {
  switch (s) {
    case 'int16': case 'int16-clamp': case 'column-w': case 'column-space':
    case 'pair-firstLine': case 'pair-hanging':
    case 'rule-negated': case 'rule-positive': case 'rule-negated-drop': case 'rule-positive-drop':
      return 'int16';
    case 'uint16': case 'uint16-clamp': case 'uint16-min': return 'uint16';
    case 'int32': return 'int32';
    case 'uint8': return '8 bits';
    case 'uint5': return '5 bits';
    case 'bits15-flag': return '15 bits';
    case 'twips-unmeasured': return '16 bits';
    default: return s;
  }
}

function wrap16(v: InspectValue): number {
  const m = mod(v, K16);
  return m >= K15 ? m - K16 : m;
}

function wrap32(v: InspectValue): number {
  const m = mod(v, K32);
  return m >= K31 ? m - K32 : m;
}

function rule(stored: number, dropAtZero: boolean): string {
  if (stored < 0) return `exact ${-stored}`;
  if (stored > 0) return `atLeast ${stored}`;
  return dropAtZero ? 'dropped' : 'atLeast 0';
}

/** What Word reads for a value outside the row's range, in the attribute's own terms. */
function reading(r: InspectRangeRule, v: InspectValue): string {
  switch (r.storage) {
    case 'int16': return String(wrap16(v));
    case 'uint16': return String(mod(v, K16));
    case 'int32': return String(wrap32(v));
    case 'uint8': return String(mod(v, 256));
    case 'uint5': return String(mod(v, 32));
    case 'pair-firstLine': {
      const s = wrap16(v);
      return s >= 0 ? `firstLine ${s}` : `hanging ${-s}`;
    }
    case 'pair-hanging': {
      const s = wrap16(negate(v));
      return s >= 0 ? `firstLine ${s}` : `hanging ${-s}`;
    }
    case 'rule-negated': return rule(wrap16(negate(v)), false);
    case 'rule-positive': return rule(wrap16(v), false);
    case 'rule-negated-drop': return rule(wrap16(negate(v)), true);
    case 'rule-positive-drop': return rule(wrap16(v), true);
    case 'bits15-flag': {
      const u = mod(v, K16);
      const flag = u >= K15;
      return `h=${flag ? u - K15 : u}${flag ? ' hRule dropped' : ''}`;
    }
    case 'int16-clamp': return String(Math.min(Math.max(wrap16(v), r.lo!), r.hi!));
    case 'uint16-clamp': return String(Math.min(Math.max(mod(v, K16), r.lo!), r.hi!));
    case 'uint16-min': return String(Math.max(mod(v, K16), r.lo!));
    case 'column-w': {
      const s = wrap16(v);
      return s < 0 ? 'computed' : String(s);
    }
    case 'column-space': {
      const s = wrap16(v);
      return s < 0 ? '-1' : String(s);
    }
    case 'twips-unmeasured': return 'changed';
    default: throw new Error(`word-integer-storage: unknown storage ${r.storage}`);
  }
}
