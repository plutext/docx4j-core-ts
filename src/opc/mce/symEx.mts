// Word's emoji, `w16se:symEx` (CR-040, WD REQ-601): Word 365 writes an emoji as an mc:AlternateContent in the run, a
// w16se:symEx in an mc:Choice Requires="w16se" and the character as w:t in the mc:Fallback, and reads the Choice. This is
// the one rule for the character such an element names, shared by the load pass (its DOM), the text model and the
// content API (the typed element). It sits here, below them all, since `src/opc/` imports nothing from `src/model/`.

/** `w16se`'s namespace, the one a Word emoji's Choice requires. */
export const W16SE_NS = 'http://schemas.microsoft.com/office/word/2015/wordml/symex';

/**
 * The character a `w16se:char` value names, docx4j's `Texts.symExText` (`e84af0b92`, CR-046 §11; WD REQ-601 and WD
 * 0.105): the code point in hex, in either case and with leading zeros (`1f600` and `0001F600` are U+1F600, as Word's
 * round symex1 read them); a private-use value as it is, whatever `w16se:font` names; nothing where the value names no
 * character: missing, empty, not hex, a surrogate (D800 to DFFF) or past 10FFFF.
 */
export function symExCharacter(code: string | null | undefined): string {
  if (typeof code !== 'string' || !/^[0-9A-Fa-f]+$/.test(code)) return '';
  const digits = code.replace(/^0+(?=.)/, '');
  if (digits.length > 6) return '';
  const cp = parseInt(digits, 16);
  if (cp > 0x10FFFF || (cp >= 0xD800 && cp <= 0xDFFF)) return '';
  return String.fromCodePoint(cp);
}

/** A typed `w16se:symEx`'s character (`symExCharacter` of its `w16se:char`). */
export function symExText(symEx: { _char?: string | null } | null | undefined): string {
  return symExCharacter(symEx?._char);
}

/** True for a `w16se:symEx` element pair, typed (`org_docx4j_w15symex.CTSymEx`). */
export function isSymEx(item: unknown): boolean {
  const el = item as { name?: { localPart?: string; namespaceURI?: string } } | null | undefined;
  return el?.name?.localPart === 'symEx' && el.name.namespaceURI === W16SE_NS;
}
