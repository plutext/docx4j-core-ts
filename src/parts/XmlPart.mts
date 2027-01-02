import { hasDoctype } from '../xml/doctype.mjs';
import { doctypeWarning } from '../opc/doctypeParts.mjs';
import { deepCopy, unmarshalNode, marshalNode, NAMESPACE_PREFIXES, type Jsonix, type MarshalOptions, type WordReading, type OutOfRange, type MisplacedChild } from '@docx4j/generated-objects-ts';
import { Part, type PartBytesOptions } from './Part.mjs';
import { PartName } from '../opc/PartName.mjs';
import { Docx4JException, PartUnmarshalException, DoctypeException, type DoctypeWarning } from '../opc/exceptions.mjs';
import { parseXml, serializeXml, encodeText, decodeXmlText, XML_DECLARATION, assertXmlCharacters } from '../xml/dom.mjs';
import { bindSnapshot, boundsOf, type Bound } from '../model/content/binder.mjs';
import { measuredRefusal } from '../opc/refusedValues.mjs';
import type { PartWarning, ValueKeptWarning, ValueOutOfRangeWarning, MisplacedContentWarning } from '../opc/mce/preprocessor.mjs';
import { repairBreaksOutsideRuns } from '../opc/repair/breaks.mjs';
import { readThroughUnknownElements } from '../opc/repair/unknownElements.mjs';
import { resolveRunPropertiesAlternateContent } from '../opc/mce/runProperties.mjs';
import { skippedAttribute, skippedElement, skippedText, type ContentSkippedWarning } from '../opc/skipped.mjs';
import { rangeOf, describeReading, UNMEASURED_RANGE } from '../model/wordIntegers.mjs';

/**
 * The element or attribute a located runtime error names, out of its message: jsonix writes
 * `w:sz/@w:val (line 7): ...` when it could place the fault and `w:bogus (line 3): ...` for an
 * element, so the location is everything before the position or the colon - and `w:sz` must not be
 * cut at its own prefix separator, which a naive split on `:` does.
 */
/** The runtime's located message: `w:sz/@w:val (line 12): reason`, the position optional. */
const LOCATION_PREFIX = /^(.+?)(?: \(line \d+(?:, column \d+)?\))?: /;

function locationOf(message: string, located: boolean): string | undefined {
  if (!located) return undefined;
  return LOCATION_PREFIX.exec(message)?.[1];
}

/** ` (line 12, column 9)`, or as much of it as is known. */
function positionOf(line: number | undefined, column: number | undefined): string {
  if (line === undefined) return '';
  return column === undefined ? ` (line ${line})` : ` (line ${line}, column ${column})`;
}

/** A value the objects facade read by Word's rule, as a warning on the part (CR-015 D8). */
function valueKept(reading: WordReading, partName: string): ValueKeptWarning {
  const node = reading.element as Element & { lineNumber?: number; columnNumber?: number };
  const name = reading.attribute;
  const attribute = node.getAttributeNodeNS?.(name.namespaceURI || null, name.localPart)?.name ?? name.localPart;
  const value = reading.value;
  const read = value === true ? 'on' : value === undefined ? 'absent' : JSON.stringify(value);
  // a form Word refuses a document for is dropped (the objects package's CR-015; CR-017 P1), and any other it can't read (CR-035 D5)
  const refused = reading.kind === 'value.refused';
  const measured = refused ? measuredRefusal(node.localName, name.localPart, reading.text) : undefined;
  const outcome = !refused ? `read as ${read}, as Word 365 reads it`
    : measured ? 'dropped: Word 365 refuses a document with this value' : 'dropped: how Word 365 reads this value has not been measured';
  // a universal measure or a width's percentage is ECMA-376's own form, read as an integer (CR-035)
  const form = reading.kind === 'value.universal' ? 'is a universal measure'
    : reading.kind === 'value.percentage' ? 'is a percentage' : 'is not a value its type allows';
  return {
    code: reading.kind, partName,
    ...(typeof node.lineNumber === 'number' ? { line: node.lineNumber } : {}),
    ...(typeof node.columnNumber === 'number' ? { column: node.columnNumber } : {}),
    element: node.nodeName, attribute, text: reading.text, value,
    ...(refused ? (measured ? { measured } : { onSave: 'lost' as const }) : {}),
    message: `${partName}: ${node.nodeName}/@${attribute}=${JSON.stringify(reading.text)}${positionOf(node.lineNumber, node.columnNumber)} ${form}; ${outcome}`,
  };
}

/**
 * An integer attribute value Word 365 reads differently, as the objects facade reports it on read or on save, as a
 * warning (CR-017 P2 and P3). The value stays as written; the message says what Word would read, the storage and the
 * range Word keeps as written, from the table entry the report names (`storage`, `property` and `rule`, objects 0.7.0).
 */
export function valueOutOfRange(report: OutOfRange, partName: string | undefined): ValueOutOfRangeWarning {
  const node = report.element as Element & { lineNumber?: number; columnNumber?: number };
  const name = report.attribute;
  const attribute = node.getAttributeNodeNS?.(name.namespaceURI || null, name.localPart)?.name ?? `w:${name.localPart}`;
  const reading = report.wordReads;
  const unmeasured = !report.storage.measured;
  // the rule beside a line or a height (`report.rule`, from the tree) decides what Word keeps there
  const range = rangeOf(report.storage, report.property, report.rule);
  const at = report.path !== undefined ? `${report.path}=${report.value}` : `${node.nodeName}/@${attribute}=${report.value}${positionOf(node.lineNumber, node.columnNumber)}`;
  const where = unmeasured
    ? `is outside ${UNMEASURED_RANGE[0]} to ${UNMEASURED_RANGE[1]}, where Word 365 changes every measured value of its kind (${node.nodeName}/@${attribute} is unmeasured); what Word reads is not known`
    : `is past what Word 365 stores there (${reading.storage}${range ? `, ${range[0]} to ${range[1]}` : ''}); Word reads it as ${describeReading(reading, name.localPart)}`;
  const prefix = partName === undefined ? '' : `${partName}: `;
  return {
    code: 'value.out_of_range', partName,
    ...(report.path === undefined && typeof node.lineNumber === 'number' ? { line: node.lineNumber } : {}),
    ...(report.path === undefined && typeof node.columnNumber === 'number' ? { column: node.columnNumber } : {}),
    ...(report.path !== undefined ? { path: report.path } : {}),
    element: node.nodeName, attribute, value: report.value, wordReads: reading.value,
    ...(reading.attribute !== undefined && reading.attribute !== name.localPart ? { readAs: `w:${reading.attribute}` } : {}),
    ...(reading.rule !== undefined ? { rule: reading.rule } : {}),
    storage: reading.storage, range,
    message: `${prefix}${at} ${where}`,
  };
}

/** What `selectObjects` needs: the engine to evaluate with, and any prefixes beyond the defaults. */
export interface SelectOptions {
  /** The engine; `pkg.selectObjects` and `Body.select` pass the package's. It is readied on the snapshot. */
  engine?: {
    ready(context?: Node): Promise<void>;
    select(expression: string, context: Node, namespaces?: Record<string, string>): Node[];
  } | undefined;
  /** Prefixes added to (or overriding) the objects package's own table. */
  namespaces?: Record<string, string> | undefined;
}

/** The last segment of an objects `TYPE_NAME`, docx4j's class name: `org_docx4j_wml.R` is `R`. */
const className = (typeName: string): string => typeName.slice(typeName.lastIndexOf('.') + 1);

/**
 * A child its container never admits, as the objects facade reports it on read or on save (its CR-017's
 * `onMisplaced`), as a warning (CR-016 D7, D2): docx4j-python's code and fields (`target.misplaced`; `holder` and `item`
 * docx4j's class names), docx4j's message after the part and the place (the path on save; the container, the child's
 * place in its list and the line on read).
 */
export function misplacedContent(report: MisplacedChild, partName: string | undefined): MisplacedContentWarning {
  type Located = Element & { lineNumber?: number; columnNumber?: number };
  const container = report.element as Located;
  const located = (report.childElement as Located | undefined) ?? container;
  const isText = report.child === '#text';
  const element = isText ? undefined : qualifiedName(report.child as Exclude<MisplacedChild['child'], '#text'>);
  const onRead = report.path === undefined;
  const line = onRead && typeof located.lineNumber === 'number' ? located.lineNumber : undefined;
  const column = onRead && typeof located.columnNumber === 'number' ? located.columnNumber : undefined;
  const shown = report.text === undefined ? '' : ` ${JSON.stringify(report.text.length > 80 ? `${report.text.slice(0, 80)}...` : report.text)}`;
  const at = onRead
    ? `${container.nodeName}${report.via === undefined ? '' : `/${report.via}`}, child ${report.index} (${element ?? 'a string'}${shown})${positionOf(line, column)}`
    : report.path;
  const prefix = partName === undefined ? '' : `${partName}: `;
  return {
    code: 'target.misplaced', partName,
    ...(line !== undefined ? { line } : {}),
    ...(column !== undefined ? { column } : {}),
    ...(onRead ? {} : { path: report.path }),
    holder: className(report.container), index: report.index,
    ...(report.childType !== undefined ? { item: className(report.childType) } : {}),
    ...(element !== undefined ? { element } : {}),
    rule: report.rule,
    ...(report.text !== undefined ? { text: report.text } : {}),
    message: `${prefix}${at}: ${report.message}`,
  };
}

/** `w:tbl` for a child's name: its prefix as the report has it, else the objects package's for the namespace. */
function qualifiedName(name: { namespaceURI: string; localPart: string; prefix?: string }): string {
  const prefix = name.prefix ?? NAMESPACE_PREFIXES[name.namespaceURI];
  return prefix ? `${prefix}:${name.localPart}` : name.localPart;
}

/** The objects package's prefix table as XPath wants it, prefix to URI; built once. */
const NAMESPACE_PREFIXES_BY_PREFIX: Record<string, string> = (() => {
  const out: Record<string, string> = {};
  for (const [uri, prefix] of Object.entries(NAMESPACE_PREFIXES)) if (prefix !== '' && !(prefix in out)) out[prefix] = uri;
  return out;
})();

const isSkipped = (w: PartWarning): w is ContentSkippedWarning => w.code === 'part.skipped';
const isLostValue = (w: PartWarning): w is ValueKeptWarning => w.code === 'value.refused' && w.onSave === 'lost';
/** What a tree lacks that its source has, and a save is held to (CR-025, CR-035 D5). */
const isLossOfTheRead = (w: PartWarning): boolean => isSkipped(w) || isLostValue(w);

/** A qualified name for a part's root element. */
export interface RootName {
  namespaceURI: string;
  localPart: string;
}

/**
 * A hook run over the DOM before unmarshalling (the MCE preprocessor); set by the package on load.
 * What it returns becomes the part's `warnings`.
 */
export type DomPreprocessor = (doc: Document, part?: XmlPart<unknown>) => void | readonly PartWarning[];

/**
 * A part whose content is a typed element of the object model (docx4j JaxbXmlPart<E>). `T` is the
 * root element's value type (`Document`, `Styles`, ...). Contents are unmarshalled on first
 * `getContents()`; once unmarshalled, `contents` is a plain property. A part that was never
 * unmarshalled is written back from its source bytes on save.
 */
export class XmlPart<T = unknown> extends Part {
  private element: Jsonix.TypedNamedValue<T> | undefined;
  private bytes: Uint8Array | undefined;
  /** Root element name used when contents are set on a new part; subclasses set it. */
  rootName: RootName | undefined;
  /** Runs over the DOM before unmarshalling; the package sets its MCE preprocessor here. */
  preprocessor: DomPreprocessor | undefined;
  private parseWarnings: readonly PartWarning[] = [];
  /** The last parse's DOCTYPE, said first among the warnings (CR-033). */
  private parsedDoctype: DoctypeWarning | undefined;
  /** Whether a read of this part met a DOCTYPE: a save after an edit writes it afresh, without one (CR-033 D4). */
  doctypeRead = false;
  /** The bytes given to `setBytes` that the tree was read from; undefined where it came from the source container. */
  private parsedBytes: Uint8Array | undefined;
  /**
   * Each private tree this part has given out (`readContents`), with what its read dropped and the bytes given to `setBytes` it came
   * from, if any: what `setContents` needs to hold it to CR-025's rule when it comes back (CR-025 section 15).
   */
  private readonly privateTrees = new WeakMap<object, { readonly lost: readonly PartWarning[]; readonly bytes: Uint8Array | undefined }>();

  constructor(partName: PartName | string, contentType: string, relationshipType: string, rootName?: RootName) {
    super(partName, contentType, relationshipType);
    this.rootName = rootName;
  }

  /** True once contents were unmarshalled or set; the part is then re-marshalled on save. */
  get isUnmarshalled(): boolean {
    return this.element !== undefined;
  }

  get isLoaded(): boolean {
    return this.element !== undefined || this.bytes !== undefined;
  }

  /**
   * True while the part holds nothing but its source: never unmarshalled, no contents or bytes set.
   * Such a part is written back byte for byte, and what a private read finds in it cannot change,
   * which is what lets a reader remember it (CR-002 section 31).
   */
  get isUntouched(): boolean {
    return this.element === undefined && this.bytes === undefined;
  }

  /**
   * What the last parse of this part reported: an mc:AlternateContent whose branches' text differs
   * (`mce.branches_differ`, CR-010 phase 1), each attribute value its type refuses that was read as
   * Word 365 reads it (`value.kept.exact`, `value.kept.invalid`, `value.truncated`, `value.refused`: CR-015 D8,
   * CR-017 P1; `value.universal`, `value.percentage`: CR-035), each integer attribute value past what Word stores, kept as written (`value.out_of_range`,
   * CR-017 P2), and each child its container never admits, kept as read but a string the runtime drops
   * (`target.misplaced`, CR-016 D7), and a w:br outside a w:r read as Word reads it (`br.outside_run`, CR-021).
   * Empty until the part is parsed, by `getContents()` or a private read, and again
   * once its contents are set, but for what a tree from `readContents()` lacks (`setContents`).
   */
  get warnings(): readonly PartWarning[] {
    return this.parseWarnings;
  }

  /** The unmarshalled contents (docx4j getJaxbElement()); throws when not yet unmarshalled. */
  get contents(): T {
    if (this.element === undefined) throw new Docx4JException(`Part ${this.partName} is not unmarshalled yet; await getContents() first`);
    return this.element.value;
  }

  /** The root element as [name, value]; undefined until unmarshalled. */
  get typedElement(): Jsonix.TypedNamedValue<T> | undefined {
    return this.element;
  }

  /** Unmarshals on first call (docx4j getContents()). */
  async getContents(): Promise<T> {
    if (this.element === undefined) {
      const bytes = this.bytes ?? (await this.loadSourceBytes());
      this.parsedBytes = this.bytes;
      if (bytes === undefined) throw new Docx4JException(`Part ${this.partName} has no content: set contents or load it from a container`);
      const doc = this.parse(bytes);
      this.preprocess(doc);
      const read = await this.unmarshal(doc);
      this.element = read.element;
      this.parseWarnings = read.warnings;
      this.rootName ??= { namespaceURI: this.element.name.namespaceURI, localPart: this.element.name.localPart };
      this.bytes = undefined;
    }
    return this.element.value;
  }

  /**
   * The contents as a **private tree**, without marking the part unmarshalled - so a part read
   * this way is still written back from its source bytes, byte for byte. The live tree is
   * returned when the part is already unmarshalled, since then the part is re-marshalled
   * anyway and a second copy would only go stale.
   *
   * This is what a reader that must not cost a part its round trip uses: `PropertyResolver`
   * reads the styles and numbering parts of a document nobody has otherwise touched.
   *
   * An editor may change the tree and give it back with `setContents`: a save then treats it as it would the part's own contents
   * changed, and doesn't lose what this read dropped without saying so (CR-025 section 15).
   */
  async readContents(): Promise<T> {
    return (await this.readElement()).value;
  }

  /**
   * `readContents()` with its root's name: the live element where the part is unmarshalled, else a private tree read
   * from the part's bytes, the part left untouched (extension, for a reader that marshals what it reads: CR-036's
   * inspector).
   */
  async readTypedElement(): Promise<Jsonix.TypedNamedValue<T>> {
    return this.readElement();
  }

  /** `readContents`'s typed element: the live one, else a private tree from the part's bytes. */
  private async readElement(): Promise<Jsonix.TypedNamedValue<T>> {
    if (this.element !== undefined) return this.element;
    const given = this.bytes;
    const bytes = given ?? (await this.loadSourceBytes());
    if (bytes === undefined) throw new Docx4JException(`Part ${this.partName} has no content: set contents or load it from a container`);
    const doc = this.parse(bytes);
    this.preprocess(doc);
    const { element, warnings } = await this.unmarshal(doc);
    const value: unknown = element.value;
    if (typeof value === 'object' && value !== null) this.privateTrees.set(value, { lost: warnings.filter(isLossOfTheRead), bytes: given });
    return element;
  }

  /**
   * Every child the part holds that its container never admits (CR-016 D6, the check on request): what a save would
   * refuse the part for, each with its path, the rule and docx4j's message naming the fix, found by the objects
   * facade's walk over the tree (a marshal to nothing); the part is not changed, and one never unmarshalled stays
   * untouched, read privately. `[]` for a part whose content is all in its place.
   */
  async checkContent(): Promise<MisplacedContentWarning[]> {
    const element = await this.readElement();
    const out: MisplacedContentWarning[] = [];
    try {
      await marshalNode(element as Jsonix.TypedNamedValue, { onMisplaced: (report) => out.push(misplacedContent(report, this.partName.name)) });
    } catch (cause) {
      // the runtime refuses to write what the walk reported (a string in a run); with nothing reported, the fault is another
      if (out.length === 0) throw new Docx4JException(`Part ${this.partName}: its content cannot be written`, { cause });
    }
    return out;
  }

  /**
   * The DOM before unmarshalling: an mc:AlternateContent in run properties replaced by the branch Word reads (CR-034), an
   * unknown w: element read through (CR-026) and a w:br outside a w:r put in a run (CR-021), as Word reads each: readings of
   * the file, not options, so ahead of the package's hook, which sees the DOM they leave. Then the hook.
   */
  private preprocess(doc: Document): void {
    const doctype = this.parsedDoctype;
    this.parseWarnings = doctype ? [doctype, ...this.preprocessed(doc)] : this.preprocessed(doc);
  }

  /**
   * Reads the part's root before anything else meets the DOM; nothing by default. A main document part reads a root other than
   * `w:document` here (WD REQ-318 to REQ-320, CR-028), throwing for one Word refuses.
   */
  protected readRoot(_doc: Document): readonly PartWarning[] {
    return [];
  }

  private preprocessed(doc: Document): readonly PartWarning[] {
    const rooted = this.readRoot(doc);
    // first, so the passes after it and the hook meet plain run properties, a branch not read gone (CR-034 D3)
    const resolved = resolveRunPropertiesAlternateContent(doc, this.partName.name);
    // ahead of CR-021's, which then gives a w:br the element held a run, as Word does (`76t42`)
    const read = readThroughUnknownElements(doc, this.partName.name);
    const repaired = repairBreaksOutsideRuns(doc, this.partName.name);
    const warnings = this.preprocessor?.(doc, this as XmlPart<unknown>);
    return [...rooted, ...resolved, ...read, ...repaired, ...(warnings ?? [])];
  }

  /**
   * Replaces the contents (docx4j setJaxbElement / setContents). The root name defaults to the part's.
   *
   * New contents are the caller's own, so what the part's read dropped is forgotten, and a save isn't refused for it: giving a part
   * the tree `getContents()` gave, or any copy of a tree, is how a caller says so. A tree this part gave out by `readContents()` is
   * still the part's source, changed: it's held to what that read dropped, however often it's given back (CR-025 section 15).
   */
  setContents(value: T, rootName?: RootName): void {
    const name = rootName ?? this.element?.name ?? this.rootName;
    if (!name) throw new Docx4JException(`Part ${this.partName}: no root element name; pass one`);
    this.element = { name: { namespaceURI: name.namespaceURI, localPart: name.localPart }, value };
    this.bytes = undefined;
    const read = typeof value === 'object' && value !== null ? this.privateTrees.get(value) : undefined;
    this.parsedBytes = read?.bytes;
    this.parseWarnings = read?.lost ?? [];
  }

  /**
   * Takes a copy of another part's contents as its own (docx4j's parts have no counterpart; CR-002 section 71). What that part's
   * read dropped is missing from the copy too, so the copy is held to CR-025's rule for it as a part that has changed: a
   * save writes it without what Word's own save drops, and is refused for the rest unless `checkLossOnSave` is off.
   */
  copyContentsOf(source: XmlPart<T>): T {
    const contents = deepCopy(source.contents);
    this.setContents(contents, source.typedElement?.name);
    this.parseWarnings = [...source.skippedByRead, ...source.valuesLostByRead].map((w) => ({ ...w, partName: this.partName.name }));
    return contents;
  }

  /** Replaces the contents with raw XML bytes; they are unmarshalled on the next getContents(). */
  setBytes(bytes: Uint8Array): void {
    this.bytes = bytes;
    this.element = undefined;
    this.parsedBytes = undefined;
  }

  /** What the read of the tree held now dropped (CR-025): nothing for a part not unmarshalled, or given contents of the caller's own. */
  get skippedByRead(): readonly ContentSkippedWarning[] {
    if (this.element === undefined) return [];
    return this.parseWarnings.filter(isSkipped);
  }

  /** The attribute values that read dropped and Word may read: `value.refused` nobody measured Word to refuse (CR-035 D5). */
  get valuesLostByRead(): readonly ValueKeptWarning[] {
    if (this.element === undefined) return [];
    return this.parseWarnings.filter(isLostValue);
  }

  /** The bytes the tree held now was read from. */
  async bytesRead(): Promise<Uint8Array | undefined> {
    return this.parsedBytes ?? this.loadSourceBytes();
  }

  /**
   * Set where the part was unmarshalled only to be read (`pkg.getSections()`, a header; CR-002 section 69): a save then
   * compares it with its source, and copies it where nothing has changed it, as it does a part holding skipped content.
   */
  openedToRead = false;

  /**
   * Whether the tree is still what its source reads as (CR-025 section 2.2): the source read again and the two marshalled
   * alike. The save has no change log to ask, so this is for a part that holds skipped content, and only that: such a part,
   * read and not changed, is copied, where a marshal would lose what the read dropped. What can't be compared counts as changed.
   */
  async isUnchangedSinceRead(): Promise<boolean> {
    if (this.element === undefined) return true;
    const bytes = await this.bytesRead();
    if (bytes === undefined) return false;
    const marshal: MarshalOptions = {};
    const normalise = this.package?.normaliseOnSave;
    if (normalise !== undefined) marshal.normaliseOnSave = normalise;
    try {
      const doc = this.parse(bytes);
      this.preprocessed(doc);
      // read with the read's callbacks, their reports discarded: without onUnexpectedElement the runtime refuses an unknown
      // element in the hosts route B skips it in (CR-026), and the part would count as changed
      const ignore = (): void => {};
      const source = await unmarshalNode<Jsonix.TypedNamedValue<T>>(doc, {
        onWordReading: ignore, onOutOfRange: ignore, onMisplaced: ignore,
        onUnexpectedElement: ignore, onUnexpectedAttribute: ignore, onUnexpectedText: ignore,
      });
      return serializeXml(await marshalNode(source as Jsonix.TypedNamedValue, marshal))
        === serializeXml(await marshalNode(this.element as Jsonix.TypedNamedValue, marshal));
    } catch {
      return false;
    }
  }

  /** Replaces the contents with XML text (docx4j setContents from a string). */
  setXml(xml: string): void {
    this.setBytes(encodeText(xml));
  }

  /** The XML as it would be saved (docx4j XmlUtils.marshaltoString on the part). */
  async getXml(): Promise<string> {
    return decodeXmlText(await this.getBytes());
  }

  /** Marshalled bytes when unmarshalled or set, else the source bytes untouched. */
  async getBytes(options?: PartBytesOptions): Promise<Uint8Array> {
    if (this.element !== undefined) return encodeText(assertXmlCharacters(XML_DECLARATION + serializeXml(await this.marshalToNode(options)), `Part ${this.partName}`));
    if (this.bytes !== undefined) return this.bytes;
    const loaded = await this.loadSourceBytes();
    if (loaded === undefined) throw new Docx4JException(`Part ${this.partName} has no content and no source container`);
    return loaded;
  }

  /**
   * The objects an XPath selects in this part, through a DOM marshalled for the purpose
   * (CR-006; docx4j `JaxbXmlPart.getJAXBNodesViaXPath`, which does it with a JAXB `Binder`).
   *
   * Each result carries the node the expression selected, the tree object behind it, the attribute
   * name when an attribute was selected, and the node's path from the root. The DOM is a **snapshot**:
   * changing it changes nothing, and a select leaves the part's own bytes alone - the marshal is
   * thrown away. Every call marshals afresh, since the tree has no change log a cached snapshot could
   * be checked against (CR-006 section 2).
   *
   * The prefixes default to the ones the objects package writes, so `//w:p[w:pPr/w:pStyle/@w:val='Heading1']`
   * needs no mapping; `options.namespaces` adds to or overrides them. The engine is the caller's
   * (`pkg.xpathEngine`: XPath 1.0 by default, 3.1 with `FontoXPathEngine`), and is readied here on
   * the snapshot itself: whether an engine can evaluate a tree is a property of the document that
   * tree is in (CR-002 section 21), and readying it on a marshal of its own would cost a second one
   * (CR-002 section 31).
   */
  async selectObjects(xpath: string, options: SelectOptions = {}): Promise<Bound[]> {
    const element = this.element ?? (await this.getContents(), this.element);
    if (element === undefined) throw new Docx4JException(`Part ${this.partName} has no contents to select over`);
    const engine = options.engine;
    if (engine === undefined) throw new Docx4JException(`selectObjects on ${this.partName} needs an XPath engine; pkg.selectObjects passes the package's`);
    const snapshot = await bindSnapshot(element);
    await engine.ready(snapshot.root);
    const namespaces = { ...NAMESPACE_PREFIXES_BY_PREFIX, ...options.namespaces };
    return boundsOf(engine.select(xpath, snapshot.root, namespaces), snapshot);
  }

  /**
   * The root element as a DOM element (docx4j XmlUtils.marshaltoW3CDomDocument). Run properties are written in
   * their normal form unless the package's `normaliseOnSave` (else the objects package's `setNormaliseOnSave`) is
   * false (CR-015 D2, the objects facade's CR-013 phase C): the tree keeps what it read.
   */
  async marshalToNode(options?: PartBytesOptions): Promise<Element> {
    if (this.element === undefined) await this.getContents();
    const marshal: MarshalOptions = {};
    const normalise = this.package?.normaliseOnSave;
    if (normalise !== undefined) marshal.normaliseOnSave = normalise;
    if (options?.onNormalised !== undefined) marshal.onNormalised = options.onNormalised;
    if (options?.onOutOfRange !== undefined) marshal.onOutOfRange = options.onOutOfRange; // the report carries its rule (objects 0.7.0)
    if (options?.onMisplaced !== undefined) marshal.onMisplaced = options.onMisplaced;
    return marshalNode(this.element as Jsonix.TypedNamedValue, marshal);
  }

  /**
   * Parses the part's bytes, and names the part when the XML is not well-formed. xmldom's error
   * (Node) carries the line and column of the fault; a browser's says them in its text, which
   * `parseXml` passes on.
   */
  private parse(bytes: Uint8Array): Document {
    const text = decodeXmlText(bytes);
    this.parsedDoctype = undefined;
    // a part ECMA-376 Part 2 defines may hold no DOCTYPE (§6.2.5 b): refused, or read as Word repairs it (CR-033)
    if (this.forbidsDoctype && hasDoctype(text)) {
      this.doctypeRead = true;
      return this.readForbiddenDoctype(text);
    }
    try {
      return parseXml(text, (summary) => {
        this.doctypeRead = true;
        this.parsedDoctype = doctypeWarning(this.partName.name, this.contentType, summary);
      });
    } catch (cause) {
      const at = (cause as { locator?: { lineNumber?: unknown; columnNumber?: unknown } } | undefined)?.locator;
      const line = typeof at?.lineNumber === 'number' ? at.lineNumber : undefined;
      const column = typeof at?.columnNumber === 'number' ? at.columnNumber : undefined;
      const reason = (cause instanceof Error ? cause.message : String(cause)).replace(/^Malformed XML: /, '');
      const failure = new PartUnmarshalException(`${this.partName}: Malformed XML${positionOf(line, column)}: ${reason}`, this.partName.name, { cause, line, column });
      const read = this.readMalformed(text, failure);
      if (read === undefined) throw failure;
      return read;
    }
  }

  /**
   * A part whose XML isn't well formed, read as far as a reader of its kind can (CR-032): undefined by default, so the parse error
   * is thrown. A relationships part reads the relationships before the break, as Word's repair does.
   */
  protected readMalformed(_text: string, _failure: PartUnmarshalException): Document | undefined {
    return undefined;
  }

  /** Whether ECMA-376 Part 2 forbids a DOCTYPE in this part (§6.2.5 b): a relationships part's, not a document part's (CR-033). */
  protected get forbidsDoctype(): boolean {
    return false;
  }

  /** A part that may hold no DOCTYPE and holds one: refused by default; a relationships part reads it as Word repairs it (CR-033). */
  protected readForbiddenDoctype(_text: string): Document {
    throw new DoctypeException(this.partName.name, 'the package is refused');
  }

  /** The warning a parse records for a DOCTYPE this part's kind reads as Word repairs it (CR-033). */
  protected set doctypeRepaired(warning: DoctypeWarning) {
    this.parsedDoctype = warning;
  }

  /**
   * Unmarshals, and names the part when the runtime refuses. The runtime's own message says what is
   * wrong and, since `@docx4j/jsonix` 3.4.0, where - `w:sz/@w:val (line 12): Argument [NaN] must be
   * an integer` - but not which part it was reading, which is the first thing a person editing a
   * part's XML needs (CR-002 section 27), nor the value it refused. The message names the part, and
   * for an attribute gives the value as written and the column too:
   * `/word/styles.xml: w:sz/@w:val="big" (line 12, column 9): Argument [NaN] must be an integer, ...`.
   * The location it found is lifted onto the exception so a caller does not parse the message; `line`
   * is undefined where the parser supplies no position, which is every browser (only xmldom carries a
   * locator).
   */
  private async unmarshal(doc: Document): Promise<{ element: Jsonix.TypedNamedValue<T>; warnings: readonly PartWarning[] }> {
    const kept: PartWarning[] = [];
    const before = this.parseWarnings;
    const partName = this.partName.name;
    // A string CR-016's walk reports as misplaced isn't reported twice: that walk runs after the text's own callback.
    const textHolders = new Map<ContentSkippedWarning, Node | null>();
    const misplacedStrings = new Set<unknown>();
    try {
      const element = await unmarshalNode<Jsonix.TypedNamedValue<T>>(doc, {
        onWordReading: (reading) => kept.push(valueKept(reading, partName)),
        onOutOfRange: (report) => kept.push(valueOutOfRange(report, partName)),
        onMisplaced: (report) => {
          kept.push(misplacedContent(report, partName));
          if (report.child === '#text') misplacedStrings.add(report.element);
        },
        // What the read drops (CR-025). These stay at this one call: objects CR-007 keeps them per call.
        onUnexpectedElement: (_name, node, classInfo) => kept.push(skippedElement(node as Element, partName, classInfo.name)),
        onUnexpectedAttribute: (name, node, classInfo) => kept.push(skippedAttribute(name, node as Element, partName, classInfo.name)),
        onUnexpectedText: (text, node, classInfo) => {
          const skipped = skippedText(text, node, partName, classInfo.name);
          textHolders.set(skipped, node.parentNode);
          kept.push(skipped);
        },
      });
      const reported = kept.filter((w) => !(w.code === 'part.skipped' && misplacedStrings.has(textHolders.get(w))));
      const warnings = reported.length > 0 ? [...before, ...reported] : before;
      // not where another read of the part has started meanwhile, or it has been given contents: what they say stands
      if (this.parseWarnings === before) this.parseWarnings = warnings;
      return { element, warnings };
    } catch (cause) {
      type LocatedNode = { lineNumber?: number; columnNumber?: number; getAttributeNS?(ns: string | null, local: string): string | null };
      const located = cause as { message?: unknown; node?: LocatedNode | undefined; attributeName?: { namespaceURI?: string; localPart?: string } | undefined; jsonixLocated?: boolean };
      const message = typeof located?.message === 'string' ? located.message : String(cause);
      const location = locationOf(message, located?.jsonixLocated === true);
      const line = typeof located?.node?.lineNumber === 'number' ? located.node.lineNumber : undefined;
      const column = typeof located?.node?.columnNumber === 'number' ? located.node.columnNumber : undefined;
      let detail = message;
      if (location !== undefined) {
        const reason = message.slice(LOCATION_PREFIX.exec(message)?.[0].length ?? 0);
        const name = located?.attributeName;
        const value = name?.localPart ? located?.node?.getAttributeNS?.(name.namespaceURI || null, name.localPart) : undefined;
        const shown = typeof value === 'string' ? `=${JSON.stringify(value.length > 80 ? `${value.slice(0, 80)}...` : value)}` : '';
        detail = `${location}${shown}${positionOf(line, column)}: ${reason}`;
      }
      throw new PartUnmarshalException(`${this.partName}: ${detail}`, this.partName.name, { cause, location, line, column });
    }
  }
}
