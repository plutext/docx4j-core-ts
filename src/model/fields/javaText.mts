// CR-012 phase 5a: the few of Java's text and number rules docx4j's field evaluators lean on, where JavaScript's differ, so
// that the ports beside this file read as the Java does.

/** Java's `String.trim()`: the characters up to U+0020 at each end, a no-break space kept. */
export function trimJava(s: string): string {
  let from = 0;
  let to = s.length;
  while (from < to && s.charCodeAt(from) <= 0x20) from++;
  while (to > from && s.charCodeAt(to - 1) <= 0x20) to--;
  return s.slice(from, to);
}

const WHITESPACE = /[\t-\r\u001c-\u0020\u1680\u2000-\u2006\u2008-\u200a\u2028\u2029\u205f\u3000]/;

/** Java's `Character.isWhitespace`: no no-break space (U+00A0, U+2007, U+202F). */
export function isWhitespace(c: string): boolean {
  return WHITESPACE.test(c);
}

/** Java's `Character.isDigit` of one UTF-16 unit: any script's decimal digit. */
export function isDigit(c: string | undefined): boolean {
  return c !== undefined && (c <= '\u007f' ? c >= '0' && c <= '9' : /^\p{Nd}$/u.test(c));
}

/** Java's `Character.isLetter` of one UTF-16 unit. */
export function isLetter(c: string | undefined): boolean {
  return c !== undefined && (c <= '\u007f' ? (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') : /^\p{L}$/u.test(c));
}

/** The value of a decimal digit of any script. */
function digitValue(c: string): number {
  // each script's ten digits are consecutive, from its zero
  let code = c.charCodeAt(0);
  if (code <= 0x39) return code - 0x30;
  let n = 0;
  while (n < 9 && /^\p{Nd}$/u.test(String.fromCharCode(code - 1))) {
    code--;
    n++;
  }
  return n;
}

/** Java's `Integer.parseInt`, or undefined where it throws. */
export function parseIntJava(s: string): number | undefined {
  const m = /^([+-]?)(\p{Nd}+)$/u.exec(s);
  if (!m) return undefined;
  let n = 0;
  for (const c of m[2]!) n = n * 10 + digitValue(c);
  if (m[1] === '-') n = -n;
  return n >= -2147483648 && n <= 2147483647 ? n : undefined;
}

const JAVA_DOUBLE = /^[+-]?(?:NaN|Infinity|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?[fFdD]?)$/;

/** Java's `Double.parseDouble` of a decimal form, or undefined where it throws (a hexadecimal form, which no field holds, too). */
export function parseDoubleJava(s: string): number | undefined {
  const t = trimJava(s);
  if (!JAVA_DOUBLE.test(t)) return undefined;
  return Number(/(?:NaN|Infinity)$/.test(t) ? t : t.replace(/[fFdD]$/, ''));
}

// --- decimal digits ---------------------------------------------------------------------------------

/** A finite number's shortest decimal digits, as `Double.toString` and `BigDecimal.valueOf` give them: `digits` times ten to the `-scale`. */
interface Decimal { readonly negative: boolean; readonly digits: string; readonly scale: number }

function decimalOf(x: number): Decimal {
  if (!Number.isFinite(x)) throw new RangeError(`${x} has no digits`);
  const m = /^(-?)(\d+)(?:\.(\d+))?(?:e([+-]\d+))?$/.exec(Object.is(x, -0) ? '0' : String(x))!;
  const fraction = m[3] ?? '';
  return { negative: m[1] === '-', digits: (m[2]! + fraction).replace(/^0+(?=\d)/, ''), scale: fraction.length - Number(m[4] ?? 0) };
}

/** The digits with their last raised by one: `199` gives `200`. */
function raised(digits: string): string {
  const out = digits.split('');
  let i = out.length - 1;
  while (i >= 0 && out[i] === '9') out[i--] = '0';
  if (i < 0) return `1${out.join('')}`;
  out[i] = String(Number(out[i]) + 1);
  return out.join('');
}

/** Digits rounded to `places` decimals, `up` deciding from what is cut off and what is kept. */
function rounded(d: Decimal, places: number, up: (cut: string, kept: string) => boolean): string {
  let { digits, scale } = d;
  if (scale < places) return digits + '0'.repeat(places - scale);
  const drop = scale - places;
  if (drop > digits.length) digits = '0'.repeat(drop - digits.length) + digits;
  const kept = digits.slice(0, digits.length - drop) || '0';
  const cut = digits.slice(digits.length - drop);
  return drop > 0 && up(cut, kept) ? raised(kept) : kept;
}

/** Digits with a point before the last `places`, as `BigDecimal.toPlainString` writes them. */
function plain(digits: string, places: number): string {
  if (places <= 0) return digits + '0'.repeat(-places);
  const all = digits.padStart(places + 1, '0');
  return `${all.slice(0, all.length - places)}.${all.slice(all.length - places)}`;
}

/** `BigDecimal.valueOf(x).setScale(places, HALF_UP).toPlainString()`: the shortest digits rounded, half away from zero. */
export function halfUp(x: number, places: number): string {
  const d = decimalOf(x);
  const digits = rounded(d, places, (cut) => cut.charCodeAt(0) >= 0x35).replace(/^0+(?=\d)/, '');
  const text = plain(digits, places);
  return d.negative && /[1-9]/.test(text) ? `-${text}` : text;
}

/**
 * A number not negative as `DecimalFormat` writes it to `places` decimals (its default, half even): the shortest digits,
 * a five exactly half way by the number's own binary value rounded to the even digit, any other by which side it is.
 */
export function halfEven(x: number, places: number): string {
  const d = decimalOf(x);
  const digits = rounded(d, places, (cut, kept) => {
    if (cut.charCodeAt(0) !== 0x35 || /[1-9]/.test(cut.slice(1))) return cut.charCodeAt(0) >= 0x35;
    // the shortest digits end at the five: the binary value is a little more, a little less, or exactly that
    const exact = x < 1e21 ? x.toFixed(100) : '';
    const after = exact.slice(exact.indexOf('.') + 1).slice(places);
    if (after !== '' && after.charCodeAt(0) < 0x35) return false;
    if (/^5.*[1-9]/.test(after)) return true;
    return Number(kept[kept.length - 1]) % 2 === 1;
  }).replace(/^0+(?=\d)/, '');
  return plain(digits, places);
}
