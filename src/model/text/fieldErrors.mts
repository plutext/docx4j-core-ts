// CR-012 section 39: the `field.error_result` warning's rule (WD REQ-529), docx4j's org.docx4j.model.text.FieldErrors.
import { FieldInstruction } from '../fields/FieldInstruction.mjs';

/**
 * How one of Word's messages begins, `Error! Bookmark not defined.`, in the languages WD REQ-529 lists, each read in a real document's field: in any
 * case, since a `\* Upper` changes the message too. French's space is a no-break one in those documents, and an ordinary or a narrow one is taken too.
 */
const MESSAGE = new RegExp('^(?:' + [
  'Error!', '¡Error!',                                                 // English, Spanish
  'Fehler!', 'Erro!', 'Errore\\.', 'Fout!',                            // German, Portuguese, Italian, Dutch
  'Erreur[ \\u00a0\\u202f]!',                                          // French
  'Fel!', 'Fejl!', 'Feil!',                                            // Swedish, Danish, Norwegian
  'Chyba!', 'Błąd!', 'Hiba!', 'Pogreška!',                             // Czech and Slovak, Polish, Hungarian, Croatian
  'Ошибка!', 'Σφάλμα!', 'שגיאה!', '錯誤!',                              // Russian, Greek, Hebrew, Chinese in traditional characters
].join('|') + ')', 'iu');

/** How a formula's own message begins: `!Syntax Error`. */
const FORMULA_MESSAGE = /^!\p{L}/u;

/** The fields whose result is what a person typed. */
const TYPED = new Set(['FORMTEXT', 'FILLIN']);

/** Whether a field's result, as the reading has it, is one of Word's error messages, and no value. `instr` is the field's instruction. */
export function isFieldError(instr: string, result: string): boolean {
  const text = result.trimStart();
  const message = MESSAGE.test(text);
  if (!message && !FORMULA_MESSAGE.test(text)) return false;
  const { name } = FieldInstruction.parse(instr);
  return message ? name === undefined || !TYPED.has(name) : name === '=';
}
