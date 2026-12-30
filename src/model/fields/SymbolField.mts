// CR-012 phase 5a: a SYMBOL field's character, docx4j's org.docx4j.model.fields.SymbolField (CR-067 section 14.4, measured).
import type { FieldInstruction } from './FieldInstruction.mjs';
import { parseIntJava, trimJava } from './javaText.mjs';

/** What Word paints for a code it cannot read (in bold). */
export const SYMBOL_ERROR = '###';

/** The fonts Word treats as symbol-encoded: their codes are glyphs, kept in the private-use range. */
const SYMBOL_FONTS = new Set(['symbol', 'wingdings', 'wingdings 2', 'wingdings 3', 'webdings', 'mt extra', 'marlett', 'bookshelf symbol 7',
  'monotype sorts', 'zapf dingbats']);

/** Windows-1252's characters from 0x80 to 0x9F, as Java decodes them: U+FFFD for the five it does not assign. */
const CP1252 = '\u20ac\ufffd\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\ufffd\u017d\ufffd'
  + '\ufffd\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\ufffd\u017e\u0178';

/**
 * A SYMBOL field as Word paints it: the character whose code is the argument (decimal, or `0x` hexadecimal). Without `\u` it
 * is a character code of the font `\f` names, 0 to 255: Windows-1252 for a text font, and for a symbol-encoded font (Symbol,
 * Wingdings) the glyph at that code in the font's private-use range, as a `w:sym` is shown. With `\u` it is a Unicode code
 * point. A code Word cannot read (none, not a number, over 255 without `\u`) is `###`.
 */
export function symbolFieldText(instr: FieldInstruction): string {
  const code = codeOf(instr.argument);
  const unicode = instr.hasSwitch('\\u');
  if (code === undefined || code < 0 || code > (unicode ? 0x10ffff : 255)) return SYMBOL_ERROR;
  if (unicode) return String.fromCodePoint(code);
  const font = instr.switchValue('\\f');
  if (font !== undefined && SYMBOL_FONTS.has(trimJava(font).toLowerCase())) return String.fromCharCode(0xf000 + code);
  return code >= 0x80 && code <= 0x9f ? CP1252[code - 0x80]! : String.fromCharCode(code);
}

function codeOf(argument: string | undefined): number | undefined {
  if (argument === undefined) return undefined;
  const s = trimJava(argument);
  if (!/^0x/i.test(s)) return parseIntJava(s);
  const hex = /^[+-]?[0-9a-f]+$/i.test(s.slice(2)) ? parseInt(s.slice(2), 16) : NaN;
  return Number.isNaN(hex) || hex > 2147483647 ? undefined : hex;
}
