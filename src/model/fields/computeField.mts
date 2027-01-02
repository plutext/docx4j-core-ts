// CR-012 phase 5a: the fields recomputed under `fields: update` (WD REQ-506), docx4j's org.docx4j.model.fields.FieldEvaluators
// (its CR-067, measured against Word 365 field by field) and the text model's FieldValues, which says which are computed.
import { compareField, ifField } from './Conditional.mjs';
import { formatInPicture, instantOfProperty, shortDateLongTime, shortDateOf } from './dates.mjs';
import { NoFieldValueError, PropertyAbsentError } from './documentProperties.mjs';
import type { FieldContext } from './FieldContext.mjs';
import { FieldInstruction } from './FieldInstruction.mjs';
import { applyAfterPicture, applyFormattingSwitches } from './formattingSwitches.mjs';
import { evaluateFormula } from './Formula.mjs';
import { parseIntJava, trimJava } from './javaText.mjs';
import { symbolFieldText } from './SymbolField.mjs';

/** A field's value before its switches, undefined where it keeps its cached result. */
type Evaluator = (instruction: FieldInstruction, context: FieldContext) => string | undefined;

/** The document-information fields, each with the property it shows as DOCPROPERTY names it. */
const DOCUMENT_INFORMATION: Readonly<Record<string, string>> = {
  AUTHOR: 'Author', COMMENTS: 'Comments', KEYWORDS: 'Keywords', LASTSAVEDBY: 'LastSavedBy', SUBJECT: 'Subject', TITLE: 'Title', REVNUM: 'RevisionNumber',
};

/** REF's switches that need numbering or layout: the cached result is kept. */
const REF_NOT_COMPUTED = new Set(['\\n', '\\r', '\\w', '\\p', '\\f']);

/**
 * A document-information field: its text argument where it has one (`AUTHOR "Jo"`: Word sets the property from it, and shows
 * it), else the property. One with no value is empty, where DOCPROPERTY of the same property is Word's error; but AUTHOR is
 * then Word's own user, which an extraction doesn't have, and REVNUM the 1 Word gives.
 */
const informationField = (name: string): Evaluator => (instruction, context) => {
  if (instruction.argument !== undefined) return instruction.argument;
  try {
    return context.property(DOCUMENT_INFORMATION[name]!);
  } catch (e) {
    if (!(e instanceof PropertyAbsentError) || name === 'REVNUM') throw e;
    if (name === 'AUTHOR') throw new NoFieldValueError(name);
    throw new PropertyAbsentError(name, '');
  }
};

/**
 * CREATEDATE and SAVEDATE: the core property's instant in the reading's zone, through the field's `\@` picture in the
 * language of its own runs, else in Word's default form for the document's default language (WD REQ-524). An absent property
 * keeps the cached result (Word's is its zero date, or the clock). Its `\*` switches are applied to it; a number format changes nothing where there is no picture.
 */
const propertyDate = (property: string): Evaluator => (instruction, context) => {
  let value: string;
  try {
    value = context.property(property);
  } catch (e) {
    if (e instanceof PropertyAbsentError) return undefined;
    throw e;
  }
  const date = instantOfProperty(value);
  const { zone } = context.source;
  if (date === undefined) return undefined;
  const picture = instruction.switchValue('\\@');
  return applyAfterPicture(instruction, '\\@', () => (picture ? formatInPicture(picture, date, context.language, zone) : shortDateLongTime(date, context.documentLanguage, zone)),
    context, picture ? undefined : () => '');
};

/** SEQ: the next of its sequence, `\r` a number to set it to, `\c` the last again, `\h` nothing shown. `\s` is not honoured. */
const sequence: Evaluator = (instruction, context) => {
  if (instruction.argument === undefined) return undefined;
  let n: number | undefined = context.sequence(instruction.argument);
  const reset = instruction.switchValue('\\r');
  if (reset) n = parseIntJava(trimJava(reset));
  else if (!instruction.hasSwitch('\\c')) n++;
  if (n === undefined) return undefined;
  context.setSequence(instruction.argument, n);
  return instruction.hasSwitch('\\h') ? '' : String(n);
};

/** SET: its value under its bookmark, for a REF, a formula or an IF after it; Word shows nothing. */
const set: Evaluator = ({ parameters }, context) => {
  if (parameters[0] === undefined) return undefined;
  const value = parameters[1] === undefined || parameters[1].startsWith('\\') ? '' : FieldInstruction.unquote(parameters[1]);
  context.setBookmark(FieldInstruction.unquote(parameters[0]), value);
  return '';
};

/** ASK: its `\d` default under its bookmark, there being nobody to ask; Word shows nothing. */
const ask: Evaluator = (instruction, context) => {
  if (instruction.argument === undefined) return undefined;
  context.setBookmark(instruction.argument, instruction.switchValue('\\d') ?? '');
  return '';
};

const listNumber: Evaluator = (_instruction, context) => (context.place.inMainStory === false ? undefined : context.listNumbers.of(context.place.node));

/** INFO: the document-information field it names, where that is computed here. */
const info: Evaluator = (instruction, context) => {
  if (instruction.argument === undefined) return undefined;
  const named = FieldInstruction.parse(instruction.parameterText);
  return named.name === undefined || named.name === 'INFO' ? undefined : valueOf(named, context);
};

/** The fields whose evaluators apply their own switches, or have none. */
const FORMAT_THEMSELVES = new Set(['=', 'CREATEDATE', 'SAVEDATE', 'SYMBOL', 'SET', 'ASK', 'INFO']);

/**
 * The fields computed: those needing neither layout, nor a clock, nor anything outside the document. Not here, and so with
 * their cached results: the layout fields (PAGE, NUMPAGES, SECTIONPAGES, PAGEREF, STYLEREF, TOC, INDEX), DATE, TIME and
 * PRINTDATE, the external ones (INCLUDETEXT, LINK, DDEAUTO, ...), a merge's (MERGEFIELD, MERGEREC, NEXTIF, ADDRESSBLOCK,
 * ...), and those that need what a package here doesn't carry: USERNAME, USERINITIALS and USERADDRESS the user, FILENAME and
 * FILESIZE the file. FORMTEXT is the walk's, from its form field data.
 */
const EVALUATORS = new Map<string, Evaluator>([
  ['DOCPROPERTY', ({ argument }, context) => (argument === undefined ? undefined : context.property(argument))],
  ['DOCVARIABLE', ({ argument }, { variables }) => (argument === undefined ? undefined : variables.get(argument))],
  ...Object.keys(DOCUMENT_INFORMATION).map((name): [string, Evaluator] => [name, informationField(name)]),
  ['CREATEDATE', propertyDate('CreateTime')],
  ['SAVEDATE', propertyDate('LastSavedTime')],
  ['INFO', info],
  ['SEQ', sequence],
  ['REF', ({ argument, parameters }, context) => (argument === undefined || parameters.some((p) => REF_NOT_COMPUTED.has(p.toLowerCase())) ? undefined
    : context.bookmark(argument))],
  ['QUOTE', ({ argument }) => argument ?? ''],
  ['SECTION', (_instruction, { place }) => (place.section === undefined ? undefined : String(place.section))],
  ['NOTEREF', ({ argument }, context) => (argument === undefined ? undefined : context.noteNumbers.get(argument.toLowerCase()))],
  ['=', evaluateFormula],
  ['COMPARE', compareField],
  ['IF', ifField],
  ['SET', set],
  ['ASK', ask],
  ['FILLIN', (instruction) => instruction.switchValue('\\d') ?? ''],
  ['NUMWORDS', (_instruction, context) => String(context.storyCounts.words)],
  ['NUMCHARS', (_instruction, context) => String(context.storyCounts.characters)],
  ['TEMPLATE', (instruction, context) => {
    if (instruction.hasSwitch('\\p')) return undefined;                // the template's path, which the package doesn't have
    context.place.needs?.('app');
    return context.source.properties.app?.template;
  }],
  ['LISTNUM', listNumber],
  ['AUTONUM', listNumber],
  ['AUTONUMLGL', listNumber],
  ['AUTONUMOUT', listNumber],
  ['SYMBOL', symbolFieldText],
]);

/** A field's value with its switches applied. */
function valueOf(instruction: FieldInstruction, context: FieldContext): string | undefined {
  const evaluator = instruction.name === undefined ? undefined : EVALUATORS.get(instruction.name);
  let value = evaluator?.(instruction, context);
  if (value === undefined || FORMAT_THEMSELVES.has(instruction.name!)) return value;
  const date = instruction.name === 'DOCPROPERTY' ? context.dateProperty(instruction.argument!) : undefined;
  if (date !== undefined) value = shortDateOf(date.clock, context.documentLanguage, date.timed);
  try {
    value = applyFormattingSwitches(instruction, value, context, date?.clock);
  } catch {
    if (date !== undefined) return undefined;                          // a date's picture nobody can read: the stored result, as a CREATEDATE keeps
    // any other picture that is refused: the value as it is
  }
  if (date !== undefined) context.wordShows = context.errorInWordFor(instruction.argument!) ?? context.wordShows;
  return value;
}

/**
 * A field's result as Word's update writes it, or undefined where it keeps its cached one: a field not computed here, or one
 * whose value can't be found. `place` says where the field stands. `context.wordShows` is then what Word shows in its place, where
 * that is known to be an error message (WD REQ-529).
 */
export function computeField(instr: string, context: FieldContext, place: FieldContext['place']): string | undefined {
  context.place = place;
  context.wordShows = undefined;
  try {
    return valueOf(FieldInstruction.parse(instr), context);
  } catch (e) {
    return e instanceof PropertyAbsentError ? e.result : undefined;    // as Word reads it, no switches on it
  }
}
