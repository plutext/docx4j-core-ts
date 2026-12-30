// CR-002 phase E, section 3.5: docx4j's two directions, under docx4j's names.
//
//   applyBindings()             = BindingHandler.applyBindings: push the custom XML values into the
//                                 bound controls, which is what Word does when it opens a document.
//   updateFromContentControls() = UpdateXmlFromDocumentSurface.updateCustomXmlParts: write what the
//                                 controls now show back into the custom XML.
//
// The Java is the reference for the shapes written (the run properties come from w:sdtPr/w:rPr, the
// value is trimmed, an empty value gives Word's placeholder run and w:showingPlcHdr, a multiline
// text control turns newlines into w:br); the departures are recorded in CR-002 section 12.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { calendarText } from '../calendarText.mjs';
import { wallClockIn } from '../dateZone.mjs';
import { shortDatePattern } from '../fields/dates.mjs';
import { deepCopy } from '@docx4j/generated-objects-ts';
import * as el from '@docx4j/generated-objects-ts/el/org_docx4j_wml';
import { sdtProperty, textOf } from '@docx4j/generated-objects-ts/builders/wml';
import { type Element, childrenOf, typeNameOf } from '../content/tree.mjs';
import type { ContentControl } from '../content/ContentControl.mjs';
import { CONTAINER_KINDS, cutToValuePlace, isBlockItem, isPositionCondition, leftShapeOf, valueCellOf, valuePlaceOf, type Cut, type LeftShape } from '../content/boundShapes.mjs';
import { liftMarkers } from '../content/markers.mjs';
import { bindPicture } from './pictures.mjs';
import { isPropertiesStoreItem } from './storeItems.mjs';
import { xpathProblem } from './xpath.mjs';
import type { CustomXmlNode } from './CustomXmlPart.mjs';

/**
 * The style Word gives placeholder text, and the text docx4j's placeholder.xml carries: Word 365's since docx4j's CR-063
 * D5 (CR-002 section 63.22), where it was Word 2010's "Click here to enter text.".
 */
export const PLACEHOLDER_STYLE = 'PlaceholderText';
export const PLACEHOLDER_TEXT = 'Click or tap here to enter text.';

/** What `applyBindings` and `updateFromContentControls` report. */
export interface BindingResult {
  /** Controls carrying a `w:dataBinding`. */
  bound: number;
  /** Controls whose value was written (into the document, or into the custom XML). */
  updated: number;
  /** Controls left alone: the part is missing, the XPath selects nothing, or the kind is not handled. */
  skipped: number;
  /**
   * What the XHTML and picture passes left or dropped, one line each (CR-005 sections 8.2 and 9; REQ-076), and each
   * control whose `w:storeItemID` names no part: bound to the part its XPath fits, as Word repairs it, or left as it is
   * where none fits (CR-020 D4); each control left because it is round more than one value's place (a table row, several
   * cells, a table, other controls), or cut to one paragraph, and what the write-back left of one (CR-002 section 73); and
   * each control whose XPath can't be evaluated (section 74).
   */
  notes?: string[];
}

/**
 * Whether a node's value is a Flat OPC package: what Word writes into the node of a mapped rich
 * text control when its content is edited, a whole `pkg:package` as escaped text (`test/README.md`
 * check 35). It is content, never a control's text - Word 2010 shows it as raw XML in a plain text
 * control bound to the same node - so neither direction moves it as text (CR-002 section 40).
 */
export function holdsFlatOpc(value: string): boolean {
  return /^\s*(<\?[^>]*\?>\s*)*<([\w.-]+:)?package[\s>]/.test(value)
    && value.includes('http://schemas.microsoft.com/office/2006/xmlPackage');
}

/**
 * Whether Word ticks a check box bound to a node of this text, untrimmed; undefined where it leaves the box as the document
 * has it (CR-002 section 75; docx4j-python's rounds cr014-cb and cr049-d). Ticked for exactly `true` or `1`, left for `true`
 * with nothing but line feeds beside it, and unticked for everything else: `TRUE`, `on`, `yes`, ` true `. docx4j's
 * `getCheckboxResult` reads the first two alike.
 */
export function checkedBy(value: string): boolean | undefined {
  if (value === 'true' || value === '1') return true;
  return value.replace(/^\n+|\n+$/g, '') === 'true' ? undefined : false;
}

/** What a control left as it is is round, in words, and what to do instead (CR-002 section 73; the policy's rule 3). */
const LEFT: Readonly<Record<LeftShape, readonly [round: string, instead: string]>> = {
  row: ['a table row', 'put a control in each cell instead'],
  cells: ['several table cells', 'put a control in each cell instead'],
  table: ['a table of several cells', 'put a control in each cell instead'],
  tableAndMore: ['a table and what stands beside it', 'put the control round the one that holds the value'],
  nestedTable: ['a cell that holds a table', "put the control round the value's own paragraph instead"],
  controls: ['other content controls', 'bind those inside it instead'],
  typedTable: ['a table', 'only a plain-text control is bound there'],
};

/** A binding whose XPath the engine couldn't evaluate, for `notes`: one such control doesn't stop the others (section 74). */
export function unevaluated(xpath: string | undefined, e: unknown): string {
  const problem = xpathProblem(e);
  return xpath ? `bound to ${xpath}, an XPath that can't be evaluated (${problem})` : 'its binding has no XPath';
}

/** The shapes round which Word opens rich text bound by `w15:dataBinding` to text without asking, and keeps the value alone (docx4j-python's round cr049-e, `new-w15r-*`). */
const TAKEN_SILENTLY: ReadonlySet<LeftShape> = new Set(['row', 'cells', 'table', 'nestedTable', 'controls']);

/** What Word does with a file holding a control left as it is, in words, where it was measured. */
function wordOn(control: ContentControl, left: LeftShape): string {
  const pr = control.sdt.sdtPr;
  if (left !== 'typedTable' && sdtProperty(pr, 'dataBinding') !== undefined) return ". Word can't open a file with such a control without repairing it";
  if (control.type === 'RichText' && sdtProperty(pr, 'richText') === undefined && TAKEN_SILENTLY.has(left)) {
    return '. Word opens a file with such a control without asking, and deletes all it holds but the value';
  }
  return '';
}

/** Why a control was left, for `notes`. */
function leftNote(control: ContentControl, left: LeftShape, xpath: string): string {
  const [round, instead] = LEFT[left];
  return `bound to ${xpath}, and round ${round}: not bound, and left as it is${wordOn(control, left)}; ${instead}`;
}

/**
 * A control's text as its node takes it (CR-002 section 60 D4, F1, F2): `textOf`'s characters, as before CR-012 phase 4
 * moved `ContentControl.text` to Office JS's, its paragraphs and breaks a line feed each, a non-breaking hyphen `-` as
 * Word writes it (check 55b), an optional hyphen U+00AD, a note reference nothing. Office JS's U+000B and U+001E are no
 * XML characters. Of a control round one cell, its first paragraph's, the one the binding writes and keeps (section 73).
 */
export function boundValueOf(control: ContentControl): string {
  const paragraph = cellBlocks(control)?.find((item) => typeNameOf(item) === 'org_docx4j_wml.P');
  return textOf((paragraph?.value ?? control.sdt.sdtContent ?? {}) as object).replace(/\u2011/g, '-');
}

/** The blocks of the one cell a control is round; undefined for any other control. */
function cellBlocks(control: ContentControl): Element[] | undefined {
  const cell = valueCellOf(control);
  return cell ? (childrenOf(cell) ?? []).filter(isBlockItem) : undefined;
}

/** docx4j ValueInserterPlainTextImpl: the runs for a value, with the w:sdtPr run properties. */
export function runsForValue(value: string, rPr: wml.RPr | undefined, multiLine: boolean): Element[] {
  if (value === '') return [placeholderRun(rPr)];
  const lines = multiLine ? value.split(/[\n\r\f]+/).filter((line) => line !== '') : [value.replace(/[\n\r\f]+/g, '')];
  const out: Element[] = [];
  lines.forEach((line, i) => {
    if (i > 0) out.push(el.r({ ...(rPr ? { rPr: deepCopy(rPr) } : {}), content: [el.br({})] }) as Element);
    const text: wml.Text = { TYPE_NAME: 'org_docx4j_wml.Text', value: line };
    if (line.startsWith(' ') || line.endsWith(' ')) text.space = 'preserve';
    out.push(el.r({ ...(rPr ? { rPr: deepCopy(rPr) } : {}), content: [el.t(text)] }) as Element);
  });
  return out;
}

/**
 * docx4j's placeholder.xml: a PlaceholderText-styled run over the control's own run properties, which goes with
 * w:showingPlcHdr; its text docx4j's, or a glossary entry's (CR-002 section 63, D8).
 */
export function placeholderRun(rPr: wml.RPr | undefined, text = PLACEHOLDER_TEXT): Element {
  const properties: wml.RPr = rPr ? deepCopy(rPr) : {};
  properties.rStyle = { val: PLACEHOLDER_STYLE };
  const t: wml.Text = { TYPE_NAME: 'org_docx4j_wml.Text', value: text };
  if (text.startsWith(' ') || text.endsWith(' ')) t.space = 'preserve';
  return el.r({ rPr: properties, content: [el.t(t)] }) as Element;
}

/**
 * A date in Word's `w:dateFormat` pattern (the .NET forms Word writes: `d MMMM yyyy`,
 * `dddd, d MMMM yyyy`, `d/MM/yyyy`), in the control's `w:lid` locale. Month and day names come
 * from `Intl`; text inside single or double quotes is literal. docx4j uses Java's
 * `SimpleDateFormat` with `dddd` mapped to `EEEE`; this is the same vocabulary. `am/pm` and
 * `AM/PM` (any mix of cases, as docx4j's `isAMPM`) are the locale's day-period names upper-cased,
 * as Word shows both (CR-020 D5, docx4j CR-058's `wordAmPm`): `h:mm am/pm` at 15:05 is `3:05 PM`.
 *
 * The date's **UTC fields** are formatted: a bound date is its nominal date, the fields as written,
 * which `w:fullDate` keeps with a `Z` and `DatePickerContentControl.fullDate` returns as a `Date` in
 * UTC, so the day shown is the same whatever the machine's time zone (CR-002 section 56).
 */
export function formatDate(pattern: string, date: Date, locale = 'en-US'): string {
  const pad = (n: number, width: number): string => String(n).padStart(width, '0');
  const name = (options: Intl.DateTimeFormatOptions): string => {
    try {
      return new Intl.DateTimeFormat(locale, { ...options, timeZone: 'UTC' }).format(date);
    } catch {
      return new Intl.DateTimeFormat('en-US', { ...options, timeZone: 'UTC' }).format(date);
    }
  };
  const hours = date.getUTCHours();
  const hours12 = hours % 12 === 0 ? 12 : hours % 12;
  const dayPeriod = (): string => {
    const of = (tag: string): string | undefined => new Intl.DateTimeFormat(tag, { hour: 'numeric', hour12: true, timeZone: 'UTC' })
      .formatToParts(date).find((part) => part.type === 'dayPeriod')?.value;
    let value: string | undefined;
    try {
      value = of(locale);
    } catch {
      value = of('en-US');
    }
    value ??= hours < 12 ? 'AM' : 'PM';
    try {
      return value.toLocaleUpperCase(locale);
    } catch {
      return value.toUpperCase();
    }
  };
  return pattern.replace(/[aA][mM]\/[pP][mM]|d{1,4}|M{1,4}|y{2,4}|H{1,2}|h{1,2}|m{1,2}|s{1,2}|tt|'[^']*'|"[^"]*"/g, (token) => {
    if (token.startsWith("'") || token.startsWith('"')) return token.slice(1, -1);
    if (token.length === 5 && token[2] === '/') return dayPeriod();
    switch (token) {
      case 'd': return String(date.getUTCDate());
      case 'dd': return pad(date.getUTCDate(), 2);
      case 'ddd': return name({ weekday: 'short' });
      case 'dddd': return name({ weekday: 'long' });
      case 'M': return String(date.getUTCMonth() + 1);
      case 'MM': return pad(date.getUTCMonth() + 1, 2);
      case 'MMM': return name({ month: 'short' });
      case 'MMMM': return name({ month: 'long' });
      case 'yy': return pad(date.getUTCFullYear() % 100, 2);
      case 'yyy': case 'yyyy': return String(date.getUTCFullYear());
      case 'H': return String(hours);
      case 'HH': return pad(hours, 2);
      case 'h': return String(hours12);
      case 'hh': return pad(hours12, 2);
      case 'm': return String(date.getUTCMinutes());
      case 'mm': return pad(date.getUTCMinutes(), 2);
      case 's': return String(date.getUTCSeconds());
      case 'ss': return pad(date.getUTCSeconds(), 2);
      case 'tt': return hours < 12 ? 'AM' : 'PM';
      default: return token;
    }
  });
}

/** Word's stored date form, `2015-01-29T00:00:00`: a nominal date's fields, with no zone (CR-002 section 56). */
function isoOf(date: Date): string {
  const pad = (n: number): string => String(n).padStart(2, '0');
  return `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}`
    + `T${pad(date.getUTCHours())}:${pad(date.getUTCMinutes())}:${pad(date.getUTCSeconds())}`;
}

/**
 * The date a bound value holds, when it is one (`2015-01-29`, `2015-01-29T00:00:00`, with seconds' fractions,
 * a `Z` or an offset), as its nominal date: the fields as written, in UTC, the zone marker ignored, so that
 * `2026-10-22T00:00:00Z` and `2026-10-22T00:00:00+05:00` are 22 October in any time zone (docx4j f62314d3b's
 * rule, as Word shows them; CR-002 section 56). A date that doesn't exist (`2026-02-30`) is not one.
 */
export function nominalDateOf(value: string): Date | undefined {
  return parsedDateOf(value)?.nominal;
}

const BOUND_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?(Z|[+-]\d{2}:?\d{2})?$/;

/** A bound value's date as its nominal fields (UTC fields of `nominal`), and its zone marker's offset in minutes, where it has one. */
function parsedDateOf(value: string): { nominal: Date; offset: number | undefined } | undefined {
  const m = BOUND_DATE.exec(value);
  if (!m) return undefined;
  const [year, month, day, hour, minute, second] = m.slice(1, 7).map((f) => Number(f ?? 0)) as [number, number, number, number, number, number];
  const date = new Date(Date.UTC(year, month - 1, day, hour, minute, second));
  // Date.UTC rolls an impossible field over (30 February is 2 March): such a value is not a date
  const exists = date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day
    && date.getUTCHours() === hour && date.getUTCMinutes() === minute && date.getUTCSeconds() === second;
  if (!exists) return undefined;
  const marker = m[7];
  const offset = marker === undefined ? undefined : marker === 'Z' ? 0
    : (marker.startsWith('-') ? -1 : 1) * (Number(marker.slice(1, 3)) * 60 + Number(marker.slice(-2)));
  return { nominal: date, offset };
}

/**
 * A bound value's date as Word shows it to a reader in `zone` (`pkg.boundDatesConvertedAsWord`, CR-018): a value carrying
 * a `Z` or an offset is the instant it names, shown on `zone`'s wall clock (Word reads the picker's `Z` as UTC and shows
 * the machine's local time: on a machine at UTC+11, `2026-10-22T15:05:00Z` shows 2:05 AM the next day; docx4j CR-058 D6's
 * probe); a value with no marker, or a date alone, is nominal, as `nominalDateOf` reads it (unmeasured in Word, the date
 * rule's point 4). The result is a nominal date in UTC fields, as every bound date here is, so `formatDate` and
 * `w:fullDate` take it unchanged.
 */
function dateAsWordShows(value: string, zone: string): Date | undefined {
  const parsed = parsedDateOf(value);
  if (!parsed || parsed.offset === undefined) return parsed?.nominal;
  const instant = new Date(parsed.nominal.getTime() - parsed.offset * 60_000);
  const clock = wallClockIn(instant, zone);
  return new Date(Date.UTC(clock.year, clock.month - 1, clock.day, clock.hour, clock.minute, clock.second));
}

/**
 * Pushes the custom XML value into one control (docx4j BindingHandler's per-sdt work). Returns
 * false when nothing was written: no binding, no part, an XPath that selects nothing or can't be evaluated, a kind
 * this phase does not handle (explicit rich text), a node holding a Flat OPC package, or a
 * picture control whose node holds no image (`notes` says which; CR-005 section 9).
 *
 * The part is the one the binding resolves to (CR-020): where its `w:storeItemID` names no part,
 * the one its XPath fits, as Word repairs it on open; a control so bound gets that part's ID in
 * its binding, as Word's save writes it (D2), and a note, as does a stale ID no part fits (D4).
 *
 * A control round more than one value's place, a table row, several cells, a table of several, a table with something beside
 * it, a cell holding a table, or other controls, is left as it is, with a note (CR-002 section 73; the policy's rule 3): Word
 * can't open a file with one without repairing it, whatever is written there, and deletes the rest. One round a paragraph or
 * one cell is left holding one paragraph, a note saying what went. An OpenDoPE position condition isn't filled.
 */
export function applyBindingTo(control: ContentControl, notes?: string[]): boolean {
  const mapping = control.xmlMapping;
  const binding = mapping.dataBinding;
  if (!binding || isPositionCondition(control)) return false;   // its XPath is a condition, and says nothing about a part
  const resolved = mapping.resolution;
  const label = control.title || control.tag || `content control ${control.id}`;
  if (!resolved) {
    if (binding.storeItemID && !isPropertiesStoreItem(binding.storeItemID)) {
      notes?.push(`${label}: store item ${binding.storeItemID} names no custom XML part, and none fits ${binding.xpath}; left as it is`);
    }
    return false;
  }
  let node: CustomXmlNode | undefined;
  try {
    node = resolved.part.selectSingleNode(binding.xpath, binding.prefixMappings);
  } catch (e) {
    notes?.push(`${label}: ${unevaluated(binding.xpath, e)}; left as it is`);
    return false;
  }
  if (!node) return false;
  const left = leftShapeOf(control);
  if (left) {
    // Word's own rich text, w15-mapped over Flat OPC, is the fragment pass's, which leaves a row and says so
    if (!holdsFlatOpc(node.text)) notes?.push(`${label}: ${leftNote(control, left, binding.xpath)}`);
    return false;
  }
  if (!bindValue(control, node.text, notes, label)) return false;
  if (resolved.repaired) {
    const stale = binding.storeItemID!;
    const id = resolved.part.id.toUpperCase();
    mapping.repairStoreItemID(stale, id);
    notes?.push(`${label}: store item ${stale} names no custom XML part; ${resolved.part.part.partName.name} ${id}`
      + (resolved.fitting > 1 ? `, the first of the ${resolved.fitting} that fit ${binding.xpath} to select a node,` : ` fits ${binding.xpath} and`)
      + ' is bound, its ID written into the control, as Word repairs it');
  }
  return true;
}

/** `applyBindingTo`'s write of a node's value into the control, by the control's kind. */
function bindValue(control: ContentControl, stored: string, notes: string[] | undefined, label: string): boolean {
  const value = stored.trim();
  // A picture control's node holds base64 image data: the picture's a:blip is pointed at a new
  // image part and the drawing kept, as docx4j's bind.xslt mode picture3 does (CR-005 section 9).
  if (control.type === 'Picture') {
    const outcome = bindPicture(control, value, { kind: 'keep' }, control.title || control.tag || `picture control ${control.id}`);
    if (outcome.note) notes?.push(outcome.note);
    return outcome.done;
  }
  // Explicit rich text is bound from flat OPC or XHTML in docx4j; deferred, as it is there for this route. A block
  // control bound by w:dataBinding is plain text to Word, w:richText or not (CR-002 section 61 H4), and is bound as text; so
  // is one round a cell (section 73).
  if (sdtProperty(control.sdt.sdtPr, 'richText') !== undefined && control.type === 'RichText') return false;
  // writing a value into a repeating section would flatten the repeat (section 12)
  if (CONTAINER_KINDS.has(control.type)) return false;
  // A Flat OPC package is a rich text control's content, not text: no control is filled with it.
  if (holdsFlatOpc(value)) return false;
  // the bookmarks and comments among the old text: those round it are kept, the rest go with it, and that is said (section 77)
  const wentWith = (lost: readonly string[]): void => {
    if (lost.length > 0) notes?.push(`${label}: the value took the place of the old text, and with it went ${lost.join(', and ')}`);
  };
  // Word holds a bound control to one paragraph: the old value's other lines go first (section 73)
  const cut = cutToValuePlace(control);
  if (cut) { notes?.push(`${label}: ${cutNote(cut)}`); wentWith(cut.lost); }

  if (control.type === 'CheckBox') {
    const checkbox = control.checkboxContentControl;
    if (!checkbox) return false;
    const checked = checkedBy(stored);
    if (checked === undefined) {
      notes?.push(`${label}: a check box bound to "true" with line feeds beside it, which Word leaves as the document has it; left so`);
      return cut !== undefined;
    }
    wentWith(checkbox.setChecked(checked));
    return true;
  }

  let display = value;
  if (control.type === 'DropDownList' || control.type === 'ComboBox') {
    const list = control.dropDownListContentControl ?? control.comboBoxContentControl;
    if (list) {
      const match = list.listItems.find((item) => item.value === value);
      if (match) display = match.displayText || value;   // an entry with no display text shows its value, as docx4j has it
      list.lastValue = value;
    }
  } else if (control.type === 'DatePicker') {
    const date = control.datePickerContentControl;
    const pkg = control.parentBody.package_ as DatePackage | undefined;
    const parsed = pkg?.boundDatesConvertedAsWord && pkg.effectiveDateTimeZone ? dateAsWordShows(value, pkg.effectiveDateTimeZone()) : nominalDateOf(value);
    if (date && parsed) {
      date.fullDate = parsed;
      // Word shows the date in w:dateFormat, not the stored form (docx4j formats it the same way)
      if (date.dateFormat !== '') display = formatDate(date.dateFormat, parsed, dateLanguageOf(control));
    }
  }

  // an empty value shows the control's placeholder in Word's form: the entry its w:placeholder names, else Word's default
  // entry for a text control, written into the glossary on save (CR-002 section 63, D8; docx4j CR-063's D2 and D3).
  // Another kind naming no entry, or one the glossary lacks, keeps docx4j's run.
  if (display === '' && control.showsWordsFormPlaceholder) {
    const place = valuePlaceOf(control);
    if (place) wentWith(liftMarkers(control, place));
    control.showPlaceholder();
    return true;
  }
  wentWith(control.setBoundContent(runsForValue(display, control.runProperties, control.isMultiLine), display === ''));
  return true;
}

/** What the binding took out of a control, in words. */
function cutNote({ blocks, text }: Cut): string {
  return `held ${blocks} other block${blocks === 1 ? '' : 's'} besides its value, removed${text ? ' with the text there' : ''}: Word holds a bound control to one paragraph, or one cell of one`;
}

/** The language a date control shows its date in: `w:lid`, else the document's default (CR-020 D5, docx4j CR-058 D2 revised); undefined for neither. */
function dateLanguageOf(control: ContentControl): string | undefined {
  const pkg = control.parentBody.package_ as DatePackage | undefined;
  return control.datePickerContentControl?.dateDisplayLocale || pkg?.propertyResolverOrUndefined?.getDocumentDefaultRPr().lang?.val || undefined;
}

/**
 * A date control's text for a date, its UTC fields (`DatePickerContentControl.setDate`): in its `w:dateFormat` and its language
 * as `applyBindings` writes it, else in Windows' short date for the language, the standard's "default date format".
 */
export function dateTextOf(control: ContentControl, date: Date): string {
  const language = dateLanguageOf(control);
  return formatDate(control.datePickerContentControl?.dateFormat || shortDatePattern(language), date, language);
}

/** Empties the node a control is bound to, where `updateFromControl` would write its value: Word shows the placeholder for an empty one. Silent where the node can't be had. */
export function emptyBoundNode(control: ContentControl): void {
  if (isPositionCondition(control) || leftShapeOf(control)) return;
  try {
    const node = control.xmlMapping.customXmlNode;
    if (node && !holdsFlatOpc(node.text)) node.text = '';
  } catch {
    // the part is not parsed, or the engine is not ready
  }
}

/** What a bound date reads of its package: the zone rule (CR-018) and the document's default language (CR-020 D5). */
interface DatePackage {
  boundDatesConvertedAsWord?: boolean;
  effectiveDateTimeZone?(): string;
  propertyResolverOrUndefined?: { getDocumentDefaultRPr(): wml.RPr };
}

/** `applyBindings` over a list of controls. */
export function applyBindingsTo(controls: ContentControl[]): BindingResult {
  const result: BindingResult = { bound: 0, updated: 0, skipped: 0 };
  const notes: string[] = [];
  for (const control of controls) {
    if (!control.xmlMapping.dataBinding) continue;
    result.bound++;
    if (applyBindingTo(control, notes)) result.updated++; else result.skipped++;
  }
  if (notes.length > 0) result.notes = notes;
  return result;
}

/**
 * Writes what one control shows back into the node it is bound to (docx4j
 * UpdateXmlFromDocumentSurface). A checkbox writes 'true' or 'false' and a list writes the entry's
 * value rather than its display text, which is what the data meant in the first place (docx4j
 * writes the rendered glyph; section 12).
 *
 * A control round more than one value's place never writes its text (CR-002 section 73; the policy's rule 3), nor does a
 * position condition: the binding leaves it as it is, so its text is the template's, not data. One round one cell writes its
 * first paragraph's, the one the binding fills. `notes` says which, where text was left.
 */
export function updateFromControl(control: ContentControl, notes?: string[]): boolean {
  if (isPositionCondition(control)) return false;
  const mapping = control.xmlMapping;
  // the node in the part the binding resolves to, a stale ID's too, its ID left as it is (CR-020 D2, docx4j's UpdateXmlFromDocumentSurface)
  const label = control.title || control.tag || `content control ${control.id}`;
  let node: CustomXmlNode | undefined;
  try {
    node = mapping.customXmlNode;
  } catch (e) {
    notes?.push(`${label}: ${unevaluated(mapping.xpath, e)}; its text is not written to the data`);
    return false;
  }
  if (!node) return false;
  const left = leftShapeOf(control);
  if (left) {
    if (!holdsFlatOpc(node.text)) notes?.push(`${label}: bound to ${mapping.xpath}, and round ${LEFT[left][0]}: its text is not written to the data`);
    return false;
  }
  // A picture control is the asynchronous pass's (updateFromPictureControl, CR-005 section 9): its
  // image's bytes go back to the node as base64, as Word 15 writes them (check 38).
  if (control.type === 'Picture') return false;
  // a block control bound by w:dataBinding is plain text to Word, w:richText or not (H4); its text goes back as text
  if (sdtProperty(control.sdt.sdtPr, 'richText') !== undefined && control.type === 'RichText') return false;
  if (CONTAINER_KINDS.has(control.type)) return false;
  // A control showing its placeholder holds no value.
  if (control.isShowingPlaceholder) return false;
  // The node holds a rich text control's content as Flat OPC: text is not written over it.
  if (holdsFlatOpc(node.text)) return false;

  let value = boundValueOf(control);
  const blocks = cellBlocks(control) ?? [];
  const first = blocks.find((item) => typeNameOf(item) === 'org_docx4j_wml.P');
  if (blocks.some((item) => item !== first && textOf(item.value as object).trim() !== '')) {
    notes?.push(`${label}: round a cell of more than one paragraph: only the first is its value, and the rest is not written to the data`);
  }
  if (control.type === 'CheckBox') {
    const checkbox = control.checkboxContentControl;
    if (!checkbox) return false;
    // data that gives the box its state already stays as written, `1` or `no` too; so does Word's `true` between line feeds in
    // a ticked one, whose box it leaves alone
    if ((checkedBy(node.text) ?? true) === checkbox.isChecked) return false;
    value = checkbox.isChecked ? 'true' : 'false';
  } else if (control.type === 'DropDownList' || control.type === 'ComboBox') {
    const list = control.dropDownListContentControl ?? control.comboBoxContentControl;
    const match = list?.listItems.find((item) => item.displayText === value);
    if (match) value = match.value;
  } else if (control.type === 'DatePicker') {
    // the control shows the formatted date; the data keeps Word's stored form (docx4j skips dates)
    const full = control.datePickerContentControl?.fullDate;
    const written = calendarText((sdtProperty(control.sdt.sdtPr, 'date')?.value as wml.CTSdtDate | undefined)?.fullDate);
    if (full) value = isoOf(full);
    else if (written !== undefined) {
      notes?.push(`${label}: its date, ${written}, doesn't exist: nothing is written to the data`);
      return false;
    }
  }
  if (node.text === value) return false;
  node.text = value;
  return true;
}

/** `updateFromContentControls` over a list of controls. */
export function updateFromControls(controls: ContentControl[]): BindingResult {
  const result: BindingResult = { bound: 0, updated: 0, skipped: 0 };
  const notes: string[] = [];
  for (const control of controls) {
    if (!control.xmlMapping.dataBinding) continue;
    // counted by the picture pass, which reads the image part (CR-005 section 9)
    if (control.type === 'Picture') continue;
    result.bound++;
    if (updateFromControl(control, notes)) result.updated++; else result.skipped++;
  }
  if (notes.length > 0) result.notes = notes;
  return result;
}
