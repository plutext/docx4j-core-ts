// CR-012 phase 2: the text model's walk, docx4j's org.docx4j.model.text.Extractor (its CR-046 section 2.3):
// scope(view(resolve(package))) in one pass over the unresolved tree, producing the block model. Branches of
// mc:AlternateContent are the content API's selected ones (`selectedBranchOf`, CR-010); the accepted and
// original views ask a `ResolvedView` what Accept All or Reject All would remove or join; markup reads every
// run with its revision. Nothing in the package is changed (REQ-204): every tree here was read before the
// walk began (`Texts`), privately where its part was not unmarshalled.
//
// Not yet here (CR-012 section 36.8): charts (phase 5c, on CR-009: nothing) and embedded packages (5d, refused by
// `TextOptions`); and an HTML, XHTML, MHT or RTF altChunk, which this package has no reader for (not expanded,
// `altchunk.not_expanded`).
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type * as math from '@docx4j/generated-objects-ts/modules/org_docx4j_math';
import type * as mce from '@docx4j/generated-objects-ts/modules/org_docx4j_mce';
import type { Part } from '../../parts/Part.mjs';
import type { PartWarning } from '../../opc/mce/preprocessor.mjs';
import { AlternativeFormatInputPart } from '../../parts/BinaryPart.mjs';
import { DiagramDataPart } from '../../parts/dml/index.mjs';
import { chunkContentType } from './altChunks.mjs';
import { smartArtLines } from './drawings.mjs';
import type { PropertyResolver } from '../properties/PropertyResolver.mjs';
import type { CellContext, TableContext } from '../properties/table.mjs';
import type { Emulator, NumberingResult } from '../listnumbering/Emulator.mjs';
import type { NumberingState } from '../listnumbering/state.mjs';
import { rPrFromElements } from '@docx4j/generated-objects-ts/builders/wml';
import { type Element, runItemsOf, selectedBranchOf, segmentsOf, hiddenRunsOf, emojiBranchOf, officeItemText, SDT_TYPES } from '../content/tree.mjs';
import type { ResolvedView } from '../content/ResolvedView.mjs';
import { deletedWithTheirField } from '../content/partlyDeletedFields.mjs';
import { rejectedPPr } from '../content/TrackedChange.mjs';
import type { TextOptions, TextModelView } from './TextOptions.mjs';
import {
  TextBlock, TextRun, TextRow, TextCell, TextField, TextNumbering, TextRevision, TextWarning, TextComment, TextImage,
  TextResult, type TextStory, type TextRunKind, type NoteType,
} from './TextResult.mjs';
import { type TextContext, type PackageTrees, type UnreadPart } from './TextContext.mjs';
import { revisionDateText } from '../content/tracking.mjs';
import { normalize } from './normalize.mjs';
import { OmmlToLatex } from '../math/OmmlToLatex.mjs';
import { computeField } from '../fields/computeField.mjs';
import { type ComputedState, FieldContext } from '../fields/FieldContext.mjs';
import { FieldInstruction } from '../fields/FieldInstruction.mjs';
import { isListNumber, storyItemsOf } from '../fields/mainStory.mjs';
import { symbolFieldText } from '../fields/SymbolField.mjs';
import { isFieldError } from './fieldErrors.mjs';
import { isSymEx, symExText } from '../../opc/mce/symEx.mjs';
import { enhanceXPath, repeatXPathBase } from '../customxml/repeatXPath.mjs';
import { LinkedPlace, type Control } from './linkedPlace.mjs';
import { bindingOf, mayBeLinkedDocument, showsText, shownValue } from './boundValues.mjs';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * Fonts whose glyphs are all one width, for the block model's `monospace` and Markdown's code. The WD's
 * definition of a monospaced font (1.3.2) is this list, docx4j's: a change goes to the specification first.
 */
const MONOSPACE = new Set([
  'courier new', 'courier', 'consolas', 'lucida console', 'lucida sans typewriter', 'menlo', 'monaco',
  'cascadia mono', 'cascadia code', 'source code pro', 'dejavu sans mono', 'liberation mono',
  'andale mono', 'fira code', 'fira mono', 'inconsolata', 'roboto mono', 'ubuntu mono', 'jetbrains mono',
  'noto sans mono', 'ocr a extended', 'letter gothic', 'pt mono', 'sf mono', 'ibm plex mono',
]);

const DECORATIVE_EXT = '{C183D7F6-B498-43B3-948B-1728B52AA6E4}';
/** The extension Office 2016 writes an SVG picture's SVG in, beside the PNG copy `a:blip/@r:embed` names. */
const SVG_BLIP_EXTENSION = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';

/** The run items that open, divide, close or instruct a complex field: all `fieldsAtBlocks` reads of a run. */
const FIELD_ITEMS = new Set(['fldChar', 'instrText', 'delInstrText', 'br', 'cr']);

/** How the view is read (docx4j `Extractor.Mode`). */
export type ExtractorMode =
  /** The view's rules: a plan for accepted and original, revisions marked for markup. */
  | 'view'
  /** A package already resolved by Accept All or Reject All (the copy route, REQ-406): no view logic. */
  | 'resolved'
  /** Content with no package to plan over: run-level revisions only, no joins or moves. */
  | 'planless';

// --- the object tree ------------------------------------------------------------------------------

type Obj = Record<string, unknown> & { TYPE_NAME?: string; PARENT?: object };

/** A list member's value: an element pair's, else the member. docx4j `unwrap`. */
function unwrap(item: unknown): unknown {
  return typeof item === 'object' && item !== null && 'value' in item && 'name' in item ? (item as Element).value : item;
}

/** A list member's element name, or ''. docx4j `name`. */
function nameOf(item: unknown): string {
  return typeof item === 'object' && item !== null && 'name' in item ? ((item as Element).name?.localPart ?? '') : '';
}

function typeOf(v: unknown): string | undefined {
  return typeof v === 'object' && v !== null ? (v as Obj).TYPE_NAME : undefined;
}

const P = 'org_docx4j_wml.P';
const R = 'org_docx4j_wml.R';
const TBL = 'org_docx4j_wml.Tbl';
const TR = 'org_docx4j_wml.Tr';
const TC = 'org_docx4j_wml.Tc';
const AC = 'org_docx4j_mce.AlternateContent';
const REVISION_TYPES = new Set(['org_docx4j_wml.RunIns', 'org_docx4j_wml.RunDel', 'org_docx4j_wml.RunTrackChange']);

const isSdt = (v: unknown): boolean => SDT_TYPES.has(typeOf(v) ?? '');
const isMath = (v: unknown): boolean => typeOf(v) === 'org_docx4j_math.CTOMath' || typeOf(v) === 'org_docx4j_math.CTOMathPara';
const on = (b: { val?: boolean } | undefined): boolean => b !== undefined && b !== null && b.val !== false;

/** The `w:ins`, `w:del`, `w:moveFrom` or `w:moveTo` a list member is, or undefined. */
function revisionHolder(item: unknown): wml.CTTrackChange | undefined {
  const v = unwrap(item);
  return REVISION_TYPES.has(typeOf(v) ?? '') ? v as wml.CTTrackChange : undefined;
}

const isInsertionName = (name: string): boolean => name === 'ins' || name === 'moveTo';

/** Run-level content a holder keeps (docx4j `runItemsOf`); not a paragraph's. */
function runItemsOfValue(v: unknown): Element[] | undefined {
  if (typeof v !== 'object' || v === null || typeOf(v) === P) return undefined;
  return runItemsOf(v);
}

/** Block-level content a container keeps (docx4j `blockItems`). */
function blockItems(v: unknown): Element[] | undefined {
  if (typeof v !== 'object' || v === null) return undefined;
  switch (typeOf(v)) {
    case 'org_docx4j_wml.Body': case 'org_docx4j_wml.Hdr': case 'org_docx4j_wml.Ftr': case 'org_docx4j_wml.CTFtnEdn':
    case 'org_docx4j_wml.Comments.Comment': case TC: case 'org_docx4j_wml.CTTxbxContent': case 'org_docx4j_wml.CTCustomXmlBlock':
    case 'org_docx4j_wml.CTCustomXmlRow': case 'org_docx4j_wml.CTCustomXmlCell':
      return ((v as { content?: Element[] }).content ??= []);
    case 'org_docx4j_wml.Document': {
      const body = (v as wml.Document).body;
      return body ? ((body as { content?: Element[] }).content ?? []) : undefined;
    }
    default: return undefined;
  }
}

/** A range marker, bookmark, permission or proofing mark: a join passes over it. */
function isMarker(item: unknown): boolean {
  const name = nameOf(item);
  return name.endsWith('RangeStart') || name.endsWith('RangeEnd') || name === 'bookmarkStart' || name === 'bookmarkEnd'
    || name === 'permStart' || name === 'permEnd' || name === 'proofErr';
}

const isBookmarkMarker = (item: unknown): boolean => nameOf(item) === 'bookmarkStart' || nameOf(item) === 'bookmarkEnd';

/** The `w:sdtPr` child of a name, or undefined. */
function sdtPrChild(pr: wml.SdtPr | undefined, local: string): Element | undefined {
  return (pr?.rPrOrAliasOrLock as Element[] | undefined)?.find((o) => nameOf(o) === local && (o as Element).name.namespaceURI === W_NS);
}

/** Whether a control is of a type, by its element's name in any namespace (`w15:repeatingSection`). */
function holdsType(pr: wml.SdtPr | undefined, local: string): boolean {
  return ((pr?.rPrOrAliasOrLock ?? []) as Element[]).some((o) => nameOf(o) === local);
}

function showingPlaceholder(pr: wml.SdtPr | undefined): boolean {
  const e = sdtPrChild(pr, 'showingPlcHdr');
  return e !== undefined && on(e.value as { val?: boolean });
}

/** What a reflective walk does at each object (docx4j `Visitor`). */
/** A drop cap's frame paragraph just read in a container's walk, for the paragraph next to take (REQ-521). */
interface DropCapState { block?: TextBlock }

interface Visitor {
  /** A typed object reached; false to go no deeper. */
  enter?(value: Obj): boolean;
  /** A list member or property value reached, before its value is entered; false to skip it. */
  item?(item: unknown): boolean;
}

/** A walk of the typed objects under `value`, in property and list order; DOM is not entered. docx4j `walk`. */
function walk(value: unknown, depth: number, visitor: Visitor): void {
  if (typeof value !== 'object' || value === null || depth > 200 || typeOf(value) === undefined) return;
  if (visitor.enter && !visitor.enter(value as Obj)) return;
  for (const key of Object.keys(value)) {
    if (key === 'PARENT' || key === 'TYPE_NAME') continue;
    const fv = (value as Obj)[key];
    if (Array.isArray(fv)) {
      for (const o of [...fv]) {
        if (typeof o !== 'object' || o === null) continue;
        if (visitor.item && !visitor.item(o)) continue;
        walk(unwrap(o), depth + 1, visitor);
      }
    } else if (typeof fv === 'object' && fv !== null) {
      if (visitor.item && !visitor.item(fv)) continue;
      walk(unwrap(fv), depth + 1, visitor);
    }
  }
}

/** The typed objects directly under `value`: its list members and object properties. docx4j `children`. */
function children(value: unknown): unknown[] {
  const out: unknown[] = [];
  if (typeof value !== 'object' || value === null || typeOf(value) === undefined) return out;
  for (const key of Object.keys(value)) {
    if (key === 'PARENT' || key === 'TYPE_NAME') continue;
    const fv = (value as Obj)[key];
    if (Array.isArray(fv)) out.push(...fv.filter((o) => typeof o === 'object' && o !== null));
    else if (typeof fv === 'object' && fv !== null) out.push(fv);
  }
  return out;
}

/** A `w:sym`'s character, or '' where it names none. */
function symbolOf(sym: wml.R.Sym | undefined): string {
  const code = sym?._char;
  if (typeof code !== 'string' || !/^[0-9A-Fa-f]{1,6}$/.test(code)) return '';
  const cp = parseInt(code, 16);
  return cp <= 0x10FFFF && !(cp >= 0xD800 && cp <= 0xDFFF) ? String.fromCodePoint(cp) : '';
}

function isMonospace(font: string | undefined): boolean {
  return font !== undefined && MONOSPACE.has(font.trim().toLowerCase());
}

function asciiFont(rPr: wml.RPr | undefined): string | undefined {
  return rPr?.rFonts?.ascii;
}

/** A revision with its author and its stamp as REQ-702 writes it: the author's local time, the offset where known (CR-012 section 23.7). */
function revisionOf(tc: { author?: string; date?: wml.XmlCalendar; dateUtc?: wml.XmlCalendar }, type: 'INSERTION' | 'DELETION'): TextRevision {
  return new TextRevision(type, tc.author, revisionDateText(tc.date, tc.dateUtc));
}

// --- where Office JS's paragraph.text puts a run's text (CR-012 section 4.4) -------------------------

interface OfficeSpan { offset: number; length: number }

/**
 * Each item's place in `Paragraph.text` (CR-012 D2, section 4.4): the content API's own reader since phase 4
 * (`segmentsOf`, Office JS's characters, hidden runs left out by the same rule), so an item that adds a
 * character there has its offset, and one it leaves out (hidden text, a comment reference) has none.
 */
function officeSpans(p: wml.P, resolver: PropertyResolver | undefined): Map<unknown, OfficeSpan> {
  const out = new Map<unknown, OfficeSpan>();
  for (const seg of segmentsOf(p, { hidden: hiddenRunsOf(resolver, p) })) {
    if (seg.math) continue;
    out.set(seg.item, { offset: seg.start, length: seg.end - seg.start });
    // Word's emoji is one segment, its element's (CR-040 D2 (a)); the text model reads each w16se:symEx in its branch,
    // `12` in Paragraph.text, so each has its own span, and a run's `officeOffset` is set where the character is as long
    let at = seg.start;
    for (const o of emojiBranchOf(seg.item) ?? []) {
      const length = (officeItemText(o) ?? '').length;
      out.set(o, { offset: at, length });
      at += length;
    }
  }
  return out;
}

// --- the walk's state -----------------------------------------------------------------------------

/** A bookmark open in the walk. */
interface Bookmark { name: string; text: string; paragraphEnded: boolean }

/** How a story's field characters pair as a view leaves them: each `end` closes the last field still open. */
interface FieldPairs {
  /** The `w:fldChar`s that begin a field with no end. */
  readonly noEnds: ReadonlySet<object>;
  /** The simple fields in whose content another field begins, separates or ends, but not all three. */
  readonly crossed: ReadonlySet<object>;
}

/** An open complex field. */
class FieldState {
  instr = '';
  result = '';
  /** How its result in the text begins, before the tracked changes in it and after them: apart in the `markup` view, where the text has both (REQ-529). */
  before = '';
  after = '';
  separated = false;
  /** `w:fldLock` on its beginning: never recomputed (REQ-506). */
  locked = false;
  /** Its result computed under `fields: update` (REQ-506): the cached result's text is not read. */
  computed: string | undefined;
  /** A HYPERLINK field's target, once its code is read (REQ-703). */
  link: string | undefined;
  /** A table of contents under `toc: false` (D12): nothing of it is read. */
  toc = false;
  /** A SET field, or a list number under `fields: cached`: its stored result is never shown (REQ-505, REQ-506). */
  hiddenResult = false;
  /** The `w:fldChar` that began it, which a list number is found by; undefined for a simple field's. */
  begin: wml.FldChar | undefined;
  /** The language in effect on the run that began it, in which its date is written (REQ-524). */
  language: (() => string | undefined) | undefined;
  /** Where its code's runs begin, for a table of contents' to be taken out again. */
  codeBlock: TextBlock | undefined;
  codeStart = 0;
  /** For a simple field's content that is passed over (`Extractor.passBy`), the fields begun before it, which it hides nothing of. */
  around: ReadonlySet<FieldState> | undefined;
  /** The paragraph whose merge floor its code raised, and the floor before. */
  floorParagraph: ParagraphState | undefined;
  previousFloor = 0;

  /** The field as a block after the one it began in starts inside it: its code's block and paragraph left behind. */
  copy(): FieldState {
    const f = new FieldState();
    f.instr = this.instr;
    f.result = this.result;
    f.before = this.before;
    f.after = this.after;
    f.separated = this.separated;
    f.locked = this.locked;
    f.computed = this.computed;
    f.link = this.link;
    f.toc = this.toc;
    f.hiddenResult = this.hiddenResult;
    f.begin = this.begin;
    f.language = this.language;
    return f;
  }

  /** Text in the document that is this field's result. */
  addResult(s: string, revision: TextRevision | undefined): void {
    this.result += s;
    if (revision?.type !== 'INSERTION') this.before = opening(this.before, s);
    if (revision?.type !== 'DELETION') this.after = opening(this.after, s);
  }
}

/** The first characters of a result, as many as an error message is known by, without the white space before them. */
function opening(start: string, s: string): string {
  return start.length >= 40 ? start : (start + s).trimStart().slice(0, 40);
}

/**
 * What a container's blocks begin inside and after, by the block's index (`Extractor.fieldsAtBlocks`): the complex fields
 * open there, and, under `fields: update`, what the fields before leave (their counters and bookmarks).
 */
export type BlockStarts = ReadonlyMap<number, { readonly open: readonly FieldState[]; readonly left?: ComputedState | undefined }>;

/** The state of a run-level walk: the revision and the control the runs are in. */
class RunState {
  constructor(
    /** markup: the innermost revision; else undefined. */
    readonly revision: TextRevision | undefined,
    /** accepted, original: inside a revision holder the view keeps (its runs are text whatever their elements). */
    readonly kept: boolean,
    readonly placeholder: boolean,
  ) {}

  withRevision(r: TextRevision | undefined, kept: boolean): RunState {
    return new RunState(r, kept, this.placeholder);
  }

  withPlaceholder(): RunState {
    return new RunState(this.revision, this.kept, true);
  }
}

const PLAIN = new RunState(undefined, false, false);

/** An item of a repeating section being read for a node the document stores no item for: its section's XPath, and the node's place. */
interface RepeatedItem { base: string; node: number }

/** How many objects may be read again for such items, so that a small file with a large store can't make a text of any size (docx4j's figure). */
const REPEAT_BUDGET = 5_000_000;

/** Where a run's text came from, for its `source` and `officeOffset`. */
interface ItemSource { run: wml.R; item: Element }

/** What follows its anchoring paragraph, or the table its anchor is in (REQ-511, REQ-518): a text box, legacy WordArt, SmartArt. */
interface Anchored {
  prefix: string;
  emit(x: Extractor, anchoring: Story, sink: TextBlock[]): void;
}

/**
 * Where a story's walk is in a table: the table, its context (built once, when a paragraph first asks), the row and the
 * cell, so that a paragraph's run properties take the table style's, its conditional formats among them, as Word reads
 * them (docx4j 99112e16c, CR-050 phase 6: "pass the cell context"; CR-012 section 32). A text box, note or comment in a
 * cell is a story of its own, outside the table.
 */
class CellFrame {
  private context: TableContext | undefined;
  private contextRead = false;
  tr: wml.Tr | undefined;
  tc: wml.Tc | undefined;

  constructor(private readonly x: Extractor, readonly tbl: wml.Tbl) {}

  /** The cell context of a paragraph with these properties, or undefined (no styles, or no row or cell yet). */
  of(pPr: wml.PPr | undefined): CellContext | undefined {
    if (this.tr === undefined || this.tc === undefined) return undefined;
    if (!this.contextRead) {
      this.contextRead = true;
      try {
        this.context = this.x.resolver?.tableContext(this.tbl);
      } catch {
        this.context = undefined;
      }
    }
    try {
      return this.context?.forParagraph(this.tr, this.tc, pPr);
    } catch {
      return undefined;
    }
  }
}

/**
 * What a bound control holds, by the document as stored (docx4j `BoundCells`): Word shows the value in the one cell of a
 * control round one cell or a table of one cell. One round a row, several cells or a larger table it reads only through a
 * repair, which leaves one cell holding the value and deletes the rest (docx4j-python's rounds cr049-w0 and cr049-w2).
 */
class BoundPlace {
  /** The first cell the view has, and the row it is in, where the control holds that. */
  cell: wml.Tc | undefined;
  row: wml.Tr | undefined;
  /** Of a table and something else, the last block, which is what Word's repair keeps (round cr049-d). */
  last: { block: unknown; index: number } | undefined;
  /** Whether the control holds a table; whether it holds nothing else. */
  readonly table: boolean;
  readonly tableOnly: boolean;
  /** Whether it is round one cell, or one table of one cell. */
  readonly one: boolean;
  /** Whether it holds other controls, but for those which only state OpenDoPE structure; whether it holds nothing but one. */
  readonly controls: boolean;
  readonly onlyAControl: boolean;
  private cells = 0;
  private tables = 0;
  private others = 0;

  constructor(private readonly x: Extractor, sdt: Control) {
    const content = sdtContentOf(sdt) ?? [];
    this.add(content, undefined, false);
    const { cells, tables, others } = this;
    if (tables > 0 && tables + others > 1) {
      content.forEach((o, index) => {
        const block = unwrap(o);
        if ((typeOf(block) === TBL || typeOf(block) === P) && !x.removes(o)) this.last = { block, index };
      });
      if (this.last && typeOf(this.last.block) === TBL) {
        this.cell = undefined;
        this.add((this.last.block as wml.Tbl).content as Element[] | undefined, undefined, false);
      }
    }
    const place = new LinkedPlace(sdt);
    this.table = tables > 0;
    this.tableOnly = tables === 1 && others === 0 && this.cell !== undefined;
    this.controls = place.controls;
    this.onlyAControl = place.onlyAControl;
    this.one = !place.holdsMoreThanOneValue && cells === 1 && others === 0 && this.cell !== undefined && (tables === 1 || this.row === undefined);
  }

  private add(content: readonly unknown[] | undefined, row: wml.Tr | undefined, outOfView: boolean): void {
    for (const o of content ?? []) {
      const v = unwrap(o);
      const tn = typeOf(v);
      const gone = outOfView || this.x.removes(o);
      if (tn === TBL) {
        this.tables++;
        this.add((v as wml.Tbl).content, undefined, gone);
      } else if (tn === TR) {
        this.add((v as wml.Tr).content, v as wml.Tr, gone);
      } else if (tn === TC) {
        this.cells++;
        if (this.cell === undefined && !gone) {
          this.cell = v as wml.Tc;
          this.row = row;
        }
      } else if (isSdt(v)) {
        this.add(sdtContentOf(v), row, gone);
      } else if (tn === AC) {
        this.add(selectedBranchOf(v as mce.AlternateContent), row, gone);
      } else if (tn === P || tn === 'org_docx4j_wml.CTAltChunk') {
        this.others++;
      } else {
        this.add(blockItems(v), row, gone);                           // a w:customXml
      }
    }
  }
}

/** The walk of one story. */
class Story {
  /** Open complex fields; [0] is the innermost (docx4j's deque head). */
  readonly fields: FieldState[] = [];
  /** What was anchored since the last flush, to follow its anchor (or its table). */
  readonly pending: Anchored[] = [];
  tableDepth = 0;
  /** The whole story's items, in which a field's end is looked for: what `blocks` is first given, unless set before. */
  items: Element[] | undefined;
  /** How its field characters pair, once it matters (`Extractor.pairingOf`). */
  pairs: FieldPairs | undefined;
  /** The table cell the walk is in, for the resolver's table context; undefined outside a table of this story. */
  cell: CellFrame | undefined;
  /** The sections ended so far (the main story only). */
  sections: (wml.SectPr | undefined)[] | undefined;
  noteType: NoteType | undefined;
  noteNumber = 0;
  noteId: string | undefined;
  private numberingState: NumberingState | undefined;

  constructor(private readonly x: Extractor, readonly kind: TextStory, readonly prefix: string, readonly part: Part | undefined) {
    if (part) x.storyParts.add(part);
  }

  /** The resolver the walk reads styles with, for `officeSpans`' hidden rule. */
  get resolver(): PropertyResolver | undefined {
    return this.x.resolver;
  }

  numbering(): NumberingState {
    this.numberingState ??= this.part === undefined ? this.x.context.numberingStates.main() : this.x.context.numberingStates.forPart(this.part);
    return this.numberingState;
  }
}

/** A paragraph being read: the block its runs go to, its address, what it anchored so far. */
class ParagraphState {
  boxes = 0;
  charts = 0;
  smartArts = 0;
  objects = 0;
  /** Whether every run with text so far is in a monospaced font; undefined before the first. */
  monospace: boolean | undefined;
  /** The formatting of the run being read (a run carrying only it), or undefined outside a run. */
  format: TextRun | undefined;
  /** The target of the `w:hyperlink` being read. */
  link: string | undefined;
  /** An equation being written, and whether it is a display one. */
  math = false;
  displayMath = false;
  /** Whether a table of contents left out (D12) is in the paragraph. */
  toc = false;
  /** The first of the block's runs a run may be merged into: a field's code starts a run of its own where it may be taken out. */
  mergeFloor = 0;
  private office: Map<unknown, OfficeSpan> | undefined;
  /** The paragraph's table cell context, for the resolver; undefined outside a table. */
  readonly cell: CellContext | undefined;

  constructor(
    readonly block: TextBlock,
    readonly p: wml.P,
    readonly address: string,
    readonly story: Story,
    /** The properties its text is formatted by in the view: those of the paragraph it is, or joins (WD REQ-408). */
    readonly pPr: wml.PPr | undefined,
  ) {
    this.cell = story.cell?.of(pPr);
  }

  /** Where an item's text is in this paragraph's `Paragraph.text`. */
  officeSpan(item: Element): OfficeSpan | undefined {
    this.office ??= officeSpans(this.p, this.story.resolver);
    return this.office.get(item);
  }
}

/**
 * The text model's walk (CR-046 section 2.3): `scope(view(resolve(package)))` in one pass over the
 * unresolved tree, producing the block model. docx4j `Extractor`, over trees read before it starts.
 */
export class Extractor {
  readonly view: TextModelView;
  readonly mode: ExtractorMode;
  /** What a view removes and joins; undefined in markup, and in the resolved and planless modes. */
  readonly plan: ResolvedView | undefined;
  readonly resolver: PropertyResolver | undefined;
  readonly warnings: TextWarning[] = [];
  private readonly warned = new Set<string>();
  /** The parts this reading took a story from, for what the walk can't meet (`partWarningsUnmet`). */
  readonly storyParts = new Set<Part>();
  /** What every address this extraction makes starts with: empty, or a chunk's address and a slash. */
  root = '';
  /** True for a reading one level down (an `altChunk`'s): none of its own chunks are expanded, and no metadata (REQ-513). */
  private isNested = false;
  /** The run properties a paragraph style and character style give, by their ids. */
  private readonly styleRPrCache = new Map<string, wml.RPr | undefined>();
  /** Bookmarks open in the walk, by id (REQ-506's REF). */
  private readonly openBookmarks = new Map<string, Bookmark>();
  /** The bookmarks' texts by lower-cased name, kept by the first reading under `fields: update` (`fields`). */
  private bookmarkTexts: Map<string, string> | undefined;
  /** `fieldsAtBlocks`' walk: paragraphs read for their field characters and instructions alone, nothing emitted. */
  private fieldsOnly = false;
  /** What Word shows in place of the field result computed last, where that is known to be an error message (REQ-529). */
  private wordShows: string | undefined;
  /** In `pairsIn`'s walk, the simple fields crossed, and the fewest fields open since the innermost began, one less at a `separate`. */
  private readonly crossed = new Set<object>();
  private fewestOpen = 0;
  /** The fields open in `pairsIn`'s walk, a `fieldsOnly` one that pairs the field characters and reads nothing else. */
  private pairing: object[] | undefined;
  /**
   * @internal The inspector's record (CR-036 D7, docx4j's `Extractor.sources`): each source object (a paragraph, a table,
   * a bound control read as its value, a WordArt shape) to the address of the first block made from it; undefined, and
   * nothing recorded, unless an inspection asks. No output changes.
   */
  sources: Map<object, string> | undefined;

  constructor(
    readonly trees: PackageTrees,
    readonly options: TextOptions,
    mode: ExtractorMode,
    readonly context: TextContext,
  ) {
    this.view = options.view;
    this.mode = trees.pkg === undefined && mode === 'view' ? 'planless' : mode;
    this.plan = this.mode === 'view' && this.view !== 'markup' ? context.plan(this.view === 'accepted') : undefined;
    this.resolver = trees.resolver;
  }

  /** @internal The inspector's record: the first block made from a source object (CR-036 D7). */
  record(source: object | undefined, address: string): void {
    if (this.sources !== undefined && source !== undefined && !this.sources.has(source)) this.sources.set(source, address);
  }

  // --- the package ------------------------------------------------------------------------------

  extract(): TextResult {
    const out: TextBlock[] = [];
    const comments = new Map<string, TextComment>();
    // a name the container held twice, the first copy read (REQ-206, CR-024): the package's, so every reading of it says so
    for (const d of this.trees.pkg?.duplicateEntries ?? []) {
      this.warn(new TextWarning(TextWarning.PACKAGE_DUPLICATE_ENTRY, undefined, undefined, undefined, d.entry, d.count));
    }
    // more than one officeDocument relationship, the last's target read (REQ-206's statement, CR-024 section 9)
    const mainParts = this.trees.pkg?.multipleMainParts;
    if (mainParts) this.warn(new TextWarning(TextWarning.PACKAGE_MULTIPLE_MAIN_PARTS, undefined, undefined, undefined, mainParts.partName, mainParts.count));
    // an External main relationship dropped, this package's own repair (REQ-206's NOTE, CR-031), and a relationships part read
    // by local name (CR-031 section 2.3): the load's, so every reading says so
    const external = this.trees.pkg?.externalMainPart;
    if (external) this.warn(new TextWarning(TextWarning.PACKAGE_EXTERNAL_MAIN_PART, undefined, undefined, undefined, external.partName, external.urls[0]));
    for (const r of this.trees.pkg?.relationshipsNamespaces ?? []) {
      this.warn(new TextWarning(TextWarning.PACKAGE_RELATIONSHIPS_NAMESPACE, undefined, undefined, undefined, r.partName, r.count));
    }
    // a relationships part that isn't well formed, the relationships before the break read (CR-032; WD 0.76): part.not_read, the
    // relationships part its selector and the count kept its detail, as docx4j raises it; a part only a lost one named is absent
    for (const r of this.trees.pkg?.relationshipsNotRead ?? []) {
      this.warn(new TextWarning(TextWarning.PART_NOT_READ, undefined, undefined, undefined, r.partName, r.count));
    }
    // a binary part a relationship names and the container lacks, read as absent at every value of repair (CR-037; WD REQ-209's
    // draft): once a part, no address, its name the selector and the relationships naming it the detail
    for (const m of this.trees.pkg?.missingParts ?? []) {
      this.warn(new TextWarning(TextWarning.PACKAGE_MISSING_PART, undefined, undefined, undefined, m.partName, m.detail));
    }
    const metadata = this.isNested ? {} : this.metadata();
    if (this.trees.unreadMain !== undefined) {
      this.warn(new TextWarning(TextWarning.CONTENT_NOT_READ, this.root.replace(/\/$/, ''), undefined, undefined, this.trees.unreadMain.partName.name));
      return new TextResult(out, comments, this.warnings, metadata, this.options);
    }
    const main = this.trees.main;
    const body = main?.document.body as { content?: Element[]; sectPr?: wml.SectPr } | undefined;
    if (!main || !body) {
      if (main) this.storyParts.add(main.part as unknown as Part);
      this.partWarningsUnmet();
      return new TextResult(out, comments, this.warnings, metadata, this.options);
    }

    // the main story, each text box after its anchor; sections recorded as they end
    const story = new Story(this, 'MAIN', `${this.root}body`, main.part);
    story.sections = [];
    const mainBlocks: TextBlock[] = [];
    this.blocks(body.content ?? [], `${this.root}body`, story, mainBlocks);
    story.sections.push(body.sectPr);
    this.context.mainRead = true;

    const headers = this.options.includes.has('headers');
    const footers = this.options.includes.has('footers');
    if (headers || footers) this.sectionsWithHeaders(story.sections, mainBlocks, headers, footers, out);
    else out.push(...mainBlocks);

    // the notes, in reference order (REQ-501, REQ-503)
    if (this.options.notes) {
      this.notes('footnote', out);
      this.notes('endnote', out);
    }

    // the glossary, last (REQ-501, REQ-516)
    if (this.options.includes.has('glossary')) this.glossary(out);

    // comments, rendered at their references (REQ-504)
    if (this.commentsIncluded()) this.comments(comments);

    this.partWarningsUnmet();
    // a bound control read as Word's repair leaves it (REQ-207, REQ-509; section 27.4)
    if (this.repairFollowed && metadata[TextResult.REPAIRED] === 'none') metadata[TextResult.REPAIRED] = 'word';
    return new TextResult(out, comments, this.warnings, metadata, this.options);
  }

  /** The result's metadata: `fields_update_on_open`, `repaired` and the document properties (REQ-801, REQ-207, REQ-515). */
  private metadata(): Record<string, unknown> {
    const metadata: Record<string, unknown> = {
      [TextResult.FIELDS_UPDATE_ON_OPEN]: this.fieldsUpdateOnOpen(),
      [TextResult.REPAIRED]: this.trees.pkg?.repaired ?? 'none',
    };
    Object.assign(metadata, this.trees.properties ?? {});
    // a properties part read for the metadata written (REQ-515), where it could not be read (WD 0.76)
    if (this.options.metadata) for (const role of ['core', 'app', 'custom'] as const) this.consult(role);
    return metadata;
  }

  /** `w:updateFields`, which every result's metadata carries: so a settings part that cannot be read is needed by every reading. */
  private fieldsUpdateOnOpen(): boolean {
    this.consult('settings');
    return on(this.trees.settings?.updateFields);
  }

  /** A part the reading needs here: `part.not_read`, once, where it could not be read (REQ-801; CR-012 section 28). */
  private consult(role: UnreadPart): void {
    const partName = this.trees.notRead.get(role);
    if (partName !== undefined) this.warn(new TextWarning(TextWarning.PART_NOT_READ, undefined, undefined, undefined, partName));
  }

  commentsIncluded(): boolean {
    return this.view === 'markup' || this.options.comments;
  }

  /** A part's or object's content as one story (`Texts.of(part)`, `Texts.of(pkg, content)`). */
  extractContent(content: unknown, kind: TextStory, prefix: string, part: Part | undefined): TextResult {
    const out: TextBlock[] = [];
    const story = new Story(this, kind, prefix, part);
    const v = unwrap(content);
    const items = blockItems(v);
    // content that is part of a story: a field that begins in it may end after it
    story.items = storyItemsOf(v);
    if (items !== undefined && typeOf(v) !== P) this.blocks(items, prefix, story, out);
    else this.blocks([content as Element], prefix, story, out);
    if (kind === 'MAIN' && prefix === 'body') this.context.mainRead = true;
    const metadata: Record<string, unknown> = {};
    if (this.trees.pkg !== undefined) metadata[TextResult.FIELDS_UPDATE_ON_OPEN] = this.fieldsUpdateOnOpen();
    this.partWarningsUnmet();
    return new TextResult(out, new Map(), this.warnings, metadata, this.options);
  }

  /** The notes of one kind, in the context's reference order (`Texts.of(notesPart)`). */
  extractNotes(type: NoteType): TextResult {
    const out: TextBlock[] = [];
    this.notes(type, out);
    this.partWarningsUnmet();
    return new TextResult(out, new Map(), this.warnings, { [TextResult.FIELDS_UPDATE_ON_OPEN]: this.fieldsUpdateOnOpen() }, this.options);
  }

  /** The comments (`Texts.of(commentsPart)`): what the view includes, in the comments part's order. */
  extractComments(): TextResult {
    const comments = new Map<string, TextComment>();
    this.comments(comments);
    this.partWarningsUnmet();
    return new TextResult([], comments, this.warnings, { [TextResult.FIELDS_UPDATE_ON_OPEN]: this.fieldsUpdateOnOpen() }, this.options);
  }

  // --- the glossary (REQ-516) -------------------------------------------------------------------

  private glossary(out: TextBlock[]): void {
    this.storyRead(this.trees.main?.part.glossaryDocumentPart);
    const g = this.trees.glossary;
    const parts = g?.tree.docParts?.docPart ?? [];
    for (let i = 0; i < parts.length; i++) {
      const body = parts[i]!.docPartBody as { content?: Element[] } | undefined;
      if (!body) continue;
      const prefix = `${this.root}glossary:${i}`;
      this.blocks(body.content ?? [], prefix, new Story(this, 'GLOSSARY', prefix, g!.part), out);
    }
  }

  // --- block level ------------------------------------------------------------------------------

  /** Block-level content into `sink`: paragraphs (joined in a view), tables, and what is transparent. */
  blocks(items: Element[] | undefined, prefix: string, story: Story, sink: TextBlock[], state: RunState = PLAIN): void {
    if (!items) return;
    story.items ??= items;
    const dropCap: DropCapState = {};
    for (let i = 0; i < items.length; i++) i = this.block(items, i, prefix, story, sink, state, dropCap);
  }

  /** A paragraph chain whose deleted mark has a table next: it joins the table's first cell's first paragraph (docx4j CR-043 section 17). */
  private pendingTableJoin: { chain: wml.P[]; addresses: string[] } | undefined;

  /**
   * The block at `items[i]` into `sink`, with the paragraphs a view joins to it; the index of the last item it took.
   * `dropCap` is a drop cap's frame paragraph just read in the same container, for the paragraph next to take (REQ-521).
   */
  private block(items: Element[], i: number, prefix: string, story: Story, sink: TextBlock[], state: RunState, dropCap: DropCapState = {}): number {
    const item = items[i]!;
    if (this.removes(item)) return i;
    const v = unwrap(item);
    const address = `${prefix}/${i}`;
    const tn = typeOf(v);
    if (tn !== P && !isMarker(item)) dropCap.block = undefined;      // a table, a control, the end: left as it is
    if (tn === P) {
      const chain: wml.P[] = [v as wml.P];
      const addresses = [address];
      let j = i;
      while (this.joinsNext(chain[chain.length - 1]!)) {
        const k = this.nextParagraph(items, j);
        if (k < 0) break;                                            // no paragraph next: only the mark goes, or what the plan says
        chain.push(unwrap(items[k]) as wml.P);
        addresses.push(`${prefix}/${k}`);
        j = k;
      }
      if (this.pendingTableJoin) {
        // the paragraph before the table whose content joins this one, its first cell's first paragraph
        chain.unshift(...this.pendingTableJoin.chain);
        addresses.unshift(...this.pendingTableJoin.addresses);
        this.pendingTableJoin = undefined;
      }
      if (this.plan?.joinsIntoTable(chain[chain.length - 1]!)) {
        // a deleted mark with a table next and text left: into the table's first cell (docx4j CR-043 section 17)
        this.pendingTableJoin = { chain, addresses };
        dropCap.block = undefined;
        return j;
      }
      const taking = dropCap.block;
      dropCap.block = undefined;
      const block = this.paragraph(chain, addresses, story, sink, state, taking);
      if (taking === undefined && block !== undefined && this.dropCapFrame(chain, block)) dropCap.block = block;
      return j;
    }
    if (tn === TBL) {
      this.table(v as wml.Tbl, address, story, sink, state);
      if (this.pendingTableJoin) {
        // the table had no paragraph to take it after all: on its own
        const { chain, addresses } = this.pendingTableJoin;
        this.pendingTableJoin = undefined;
        this.paragraph(chain, addresses, story, sink, state);
      }
      dropCap.block = undefined;
    } else if (isSdt(v) && this.unwraps(item)) {
      // an inserted control rejected: its content in its place, its properties gone
      this.blocks(sdtContentOf(v), address, story, sink, state);
    } else if (isSdt(v)) {
      const sdt = v as wml.SdtBlock;
      let bound = this.bound(sdt, address);
      if (bound !== undefined) {
        const around = new BoundPlace(this, sdt);
        if (around.table || around.controls) {
          const repaired = !around.one && this.repairLeavesValue(sdt, bound);
          if (around.onlyAControl && !mayBeLinkedDocument(sdt.sdtPr)) {
            // the inner control's own text; it is what Word's repair leaves too, but for one bound by w15:dataBinding with no type
            // (docx4j-python's round cr049-e)
            bound = undefined;
          } else if (around.one || (repaired && around.tableOnly)) {
            // the value, in the table's one cell (REQ-509)
            this.valueInOneCell(around, bound, () => this.blocks(sdtContentOf(v), address, story, sink, state));
            return i;
          } else if (!repaired) {
            bound = undefined;                                        // the stored text
          } else if (around.last && typeOf(around.last.block) === TBL && around.cell) {
            const { block, index } = around.last;
            this.valueInOneCell(around, bound, () => this.table(block as wml.Tbl, `${address}/${index}`, story, sink, state));
            return i;
          } else if (around.last && typeOf(around.last.block) === P) {
            this.record(sdt, address);
            this.boundParagraph([around.last.block], bound, address, sdt, story, sink, state);
            return i;
          }
        }
      }
      if (bound !== undefined) {
        // bound at block level: its value as one paragraph, its content's first (REQ-509)
        this.record(sdt, address);
        this.boundParagraph(sdtContentOf(v) ?? [], bound, address, sdt, story, sink, state);
        return i;
      }
      if (this.repeated(sdt, address, (items) => this.blocks(items, address, story, sink, state))) return i;
      const placeholder = showingPlaceholder(sdt.sdtPr);
      if (placeholder && !this.options.placeholders) return i;
      this.blocks(sdtContentOf(v), address, story, sink, placeholder ? state.withPlaceholder() : state);
    } else if (tn === 'org_docx4j_wml.CTAltChunk') {
      this.altChunk(v as wml.CTAltChunk, address, story, sink);
    } else if (isBookmarkMarker(item)) {
      this.bookmark(item);
    } else if (tn === AC) {
      const ac = v as mce.AlternateContent;
      this.compareBranches(ac, address, story);
      this.blocks(selectedBranchOf(ac), address, story, sink, state);
    } else if (revisionHolder(item) !== undefined) {
      this.blocks(runItemsOfValue(v), address, story, sink, this.holderState(item, state));
    } else {
      const inner = blockItems(v);
      if (inner) this.blocks(inner, address, story, sink, state);
    }
    return i;
  }

  // --- some of a container's blocks (CR-012 section 17.13) -----------------------------------------

  /**
   * Some of a container's blocks, by their indices, each as `extractContent` reads it in the whole: a
   * paragraph the view joins to one before it gives nothing (its text is in that one's block), and each
   * block starts inside the complex fields open where it begins (`starts`, from `fieldsAtBlocks`), so that
   * a table of contents left out (D12) is left out here too. Each block is read as a story of its own.
   */
  extractBlocks(content: unknown, kind: TextStory, prefix: string, part: Part | undefined, indices: readonly number[], starts: BlockStarts): TextResult {
    const out: TextBlock[] = [];
    const items = blockItems(unwrap(content)) ?? [];
    for (const i of [...new Set(indices)].sort((a, b) => a - b)) {
      if (!(i >= 0 && i < items.length) || this.joinedFromBefore(items, i)) continue;
      const story = new Story(this, kind, prefix, part);
      story.items = storyItemsOf(unwrap(content)) ?? items;
      const start = starts.get(i);
      for (const f of start?.open ?? []) story.fields.push(f.copy());
      if (start?.left) this.fields()?.restore(start.left);
      this.block(items, i, prefix, story, out, PLAIN);
    }
    return new TextResult(out, new Map(), this.warnings, { [TextResult.FIELDS_UPDATE_ON_OPEN]: this.fieldsUpdateOnOpen() }, this.options);
  }

  /**
   * The complex fields open where each of a container's blocks begins, for `extractBlocks`: a walk of the
   * blocks reading field characters and instructions alone (`fieldsOnly`), as the whole walk reads them.
   * Blocks with none open are not in the map. Its own context and warnings, so the reading leaves no trace.
   */
  static fieldsAtBlocks(trees: PackageTrees, options: TextOptions, mode: ExtractorMode, context: TextContext, content: unknown, kind: TextStory, prefix: string, part: Part | undefined): BlockStarts {
    const x = new Extractor(trees, options, mode, context.sibling());
    x.fieldsOnly = true;
    const starts = new Map<number, { open: FieldState[]; left: ComputedState | undefined }>();
    const items = blockItems(unwrap(content)) ?? [];
    const story = new Story(x, kind, prefix, part);
    story.items = storyItemsOf(unwrap(content)) ?? items;
    const sink: TextBlock[] = [];
    for (let i = 0; i < items.length; i++) {
      const left = x.context.fields?.state();
      if (story.fields.length > 0 || left) starts.set(i, { open: story.fields.map((f) => f.copy()), left });
      i = x.block(items, i, prefix, story, sink, PLAIN);
      sink.length = 0;
    }
    return starts;
  }

  /**
   * Whether the field `begin` begins has no end in its story as the view leaves it. Each end closes the last field still
   * open, so what is open where the story ends has none. Such a field is no field, as in Word: it is never computed, is no
   * link and hides nothing, and its code and what follows are the document's text (CR-012 section 36.9).
   */
  private hasNoEnd(begin: wml.FldChar, story: Story): boolean {
    return this.pairingOf(story)?.noEnds.has(begin) ?? false;
  }

  /** How the story's field characters pair in the view; undefined in the walk that finds out, and for content of no story. */
  private pairingOf(story: Story): FieldPairs | undefined {
    const { items } = story;
    if (this.pairing || !items) return undefined;
    return story.pairs ??= this.pairsIn(items, story);
  }

  /** The story's field characters paired, once in a context for a view. */
  private pairsIn(items: Element[], story: Story): FieldPairs {
    const o = this.options.copy();
    // what decides nothing here, so that the readings of one context share the answer
    o.fields = 'cached';
    o.altchunks = false;
    o.smartart = false;
    o.fieldCodes = false;
    return this.context.blockStarts(items, `fieldPairs ${this.mode} ${JSON.stringify(o.toMap())}`, () => {
      const x = new Extractor(this.trees, o, this.mode, this.context.sibling());
      x.fieldsOnly = true;
      x.pairing = [];
      x.blocks(items, story.prefix, new Story(x, story.kind, story.prefix, story.part), []);
      return { noEnds: new Set(x.pairing), crossed: x.crossed };
    });
  }

  /**
   * Whether an instruction is in no field's code in the document as stored, whatever is tracked: the code of a field with
   * no end, or one in a field's result, which Word shows as text (section 36.9). One that only the view leaves outside
   * every field, by a field deleted in part whose ends are in different cells or containers, is not.
   */
  private isTextCode(instr: unknown, story: Story): boolean {
    const { items } = story;
    return items !== undefined && this.context.blockStarts(items, 'codeInNoField', () => codeInNoField(items)).has(instr as object);
  }

  /** Whether the view joins the paragraph at `items[i]` to one before it: the item before it, past markers and what the view removes, is a paragraph whose mark goes. */
  private joinedFromBefore(items: Element[], i: number): boolean {
    if (typeOf(unwrap(items[i])) !== P) return false;
    for (let k = i - 1; k >= 0; k--) {
      const item = items[k];
      if (isMarker(item) || this.removes(item)) continue;
      const v = unwrap(item);
      return typeOf(v) === P && this.joinsNext(v as wml.P);
    }
    return false;
  }

  /** The index of the paragraph a paragraph joins: the next in the list past markers and what the view removes, or -1. */
  private nextParagraph(items: Element[], from: number): number {
    for (let k = from + 1; k < items.length; k++) {
      const item = items[k];
      if (isMarker(item) || this.removes(item)) continue;
      return typeOf(unwrap(item)) === P ? k : -1;
    }
    return -1;
  }

  /**
   * A paragraph chain's block into the sink, returned; undefined where it makes none. A drop cap's frame paragraph read
   * just before (`dropCap`; REQ-521) is taken in at its start.
   */
  private paragraph(chain: wml.P[], addresses: string[], story: Story, sink: TextBlock[], state: RunState, dropCap?: TextBlock): TextBlock | undefined {
    const first = chain[0]!;
    const last = chain[chain.length - 1]!;
    const block = new TextBlock('PARAGRAPH', story.kind, addresses[0]!);
    this.consult('styles');                                           // every block is resolved through the part's defaults
    // a joined paragraph keeps the last one's properties (CR-043's join), and all its text is in that one's style (WD REQ-408);
    // under a plan, a paragraph whose mark is gone with no paragraph next takes what Word gives it (docx4j CR-043 section 17)
    const pPr = this.viewPPr(last);
    if (this.fieldsOnly) {
      const shown = this.boundText !== undefined;                     // a bound value holds no field
      this.boundText = undefined;
      if (!shown) for (let c = 0; c < chain.length; c++) this.runs(chain[c]!.content as Element[] | undefined, new ParagraphState(block, chain[c]!, addresses[c]!, story, pPr), state);
      return undefined;
    }
    if (chain.length > 1) block.joined = addresses.slice(1);
    block.paraId = first.paraId;
    block.source = first;
    block.style = pPr?.pStyle?.val;
    block.noteType = story.noteType;
    block.noteNumber = story.noteNumber;
    block.noteId = story.noteId;
    let monospace: boolean | undefined;
    let toc = false;
    for (let c = 0; c < chain.length; c++) {
      const p = chain[c]!;
      block.revisions += markRevisions(p);
      const para = new ParagraphState(block, p, addresses[c]!, story, pPr);
      const startsInToc = inToc(story);
      const value = this.boundText;
      this.boundText = undefined;
      if (value !== undefined) this.text(para, value, false, state);
      else this.runs(p.content as Element[] | undefined, para, state);
      if (startsInToc || para.toc || inToc(story)) toc = true;
      if (para.monospace !== undefined) monospace = monospace === undefined ? para.monospace : monospace && para.monospace;
    }
    for (const b of this.openBookmarks.values()) b.paragraphEnded = true;
    block.monospace = monospace === true;
    this.properties(block, last);
    const markHidden = this.isHiddenMark(pPr, story.cell?.of(pPr));
    const anyVisible = block.runs.some((r) => !r.hidden);
    const hiddenParagraph = markHidden && !anyVisible;
    if (hiddenParagraph && !this.options.hidden) {
      // runs and mark hidden: no line at all (REQ-507)
      block.runs.length = 0;
      this.flushIfOutsideTable(story, sink);
      this.endSection(last, story);
      return undefined;
    }
    block.hidden = hiddenParagraph;
    if (!this.options.hidden) {
      for (let k = block.runs.length - 1; k >= 0; k--) if (block.runs[k]!.hidden) block.runs.splice(k, 1);
    }
    if (toc && block.runs.length === 0) {
      // a table of contents' paragraph, under toc: false (D12): no line at all
      this.flushIfOutsideTable(story, sink);
      this.endSection(last, story);
      return undefined;
    }
    // one count per paragraph: the label (list_labels) and the numbering's value come from it
    if (this.trees.pkg !== undefined && (this.options.listLabels || block.numbering !== undefined)) {
      const counted = this.count(last, story);
      if (this.options.listLabels) block.listLabel = listLabel(counted);
      if (block.numbering !== undefined && counted !== undefined && !counted.notNumbered) block.numbering.value = counted.count;
    }
    block.section = story.sections?.length ?? 0;
    for (const p of chain) this.record(p, block.address);
    if (dropCap === undefined || !this.joinDropCap(dropCap, block, story, sink)) sink.push(block);
    this.flushIfOutsideTable(story, sink);
    this.endSection(last, story);
    return block;
  }

  /**
   * Whether a paragraph just read is a drop cap's frame, for the paragraph next to take (REQ-521; CR-012 section 24.3):
   * under `drop_caps: join`, one `w:p` whose `w:framePr/@w:dropCap` (its own, or its style's) is `drop` or `margin`, whose
   * text is at most one word (no white space and no space character, U+00A0 included), and which ends no section.
   */
  private dropCapFrame(chain: wml.P[], block: TextBlock): boolean {
    if (this.options.dropCaps !== 'join' || chain.length !== 1) return false;
    const p = chain[0]!;
    if (p.pPr?.sectPr) return false;
    // Java's Character.isWhitespace or isSpaceChar, docx4j's test
    if (/[\t-\r\x1C-\x1F\p{Z}]/u.test(block.text)) return false;
    let pPr = this.viewPPr(p);
    if (this.resolver) {
      try {
        pPr = this.resolver.getEffectivePPr(pPr);
      } catch {
        // the paragraph's own properties, as read
      }
    }
    const dropCap = pPr?.framePr?.dropCap;
    return dropCap === 'drop' || dropCap === 'margin';
  }

  /**
   * A drop cap's frame paragraph joined to the block after it (REQ-521): its runs and fields put at the block's start with
   * no separator, the block (its address, its properties) in the frame's place in the sink, so that what the frame
   * anchored still follows it; the warning `paragraph.drop_cap_joined` at the frame's address. The letter's run merges
   * into the word's first run on docx4j's rule (the same kind, hidden and placeholder flags, revision and formatting; D6,
   * Jason 2026-11-02), which replaces section 4.4's `officeOffset` contiguity rule at this one join, the two runs' text
   * coming from two paragraphs' `Paragraph.text`: the merged run keeps the letter's source, and its `officeOffset` is
   * undefined. False, and nothing done, where the frame is not in the sink.
   */
  private joinDropCap(frame: TextBlock, block: TextBlock, story: Story, sink: TextBlock[]): boolean {
    const at = sink.lastIndexOf(frame);
    if (at < 0) return false;
    const runs = [...frame.runs];
    let first = 0;
    if (runs.length > 0 && block.runs.length > 0) {
      const left = runs[runs.length - 1]!;
      const right = block.runs[0]!;
      if (left.kind === 'TEXT' && right.kind === 'TEXT' && !left.math && !right.math && left.hidden === right.hidden
        && left.placeholder === right.placeholder && sameRevision(left.revision, right.revision) && left.sameFormat(right)) {
        const merged = new TextRun('TEXT', left.text + right.text, left.revision);
        merged.hidden = left.hidden;
        merged.placeholder = left.placeholder;
        merged.copyFormat(left);
        merged.source = left.source;
        runs[runs.length - 1] = merged;
        first = 1;
      }
    }
    runs.push(...block.runs.slice(first));
    block.runs.length = 0;
    block.runs.push(...runs);
    block.fields.unshift(...frame.fields);
    block.revisions += frame.revisions;
    block.hidden = block.hidden && frame.hidden;
    sink[at] = block;
    if (this.sources !== undefined && frame.source !== undefined) this.sources.set(frame.source, block.address);
    this.warn(new TextWarning(TextWarning.DROP_CAP_JOINED, frame.address, undefined, undefined, story.part?.partName.name));
    return true;
  }

  private endSection(last: wml.P, story: Story): void {
    if (story.sections && story.tableDepth === 0 && last.pPr?.sectPr) story.sections.push(last.pPr.sectPr);
  }

  private flushIfOutsideTable(story: Story, sink: TextBlock[]): void {
    if (story.tableDepth > 0 || story.pending.length === 0) return;
    const items = story.pending.splice(0);
    for (const item of items) {
      const blocks: TextBlock[] = [];
      item.emit(this, story, blocks);
      const section = story.sections?.length ?? 0;
      for (const b of blocks) b.section = section;
      sink.push(...blocks);
    }
  }

  // --- altChunk (REQ-513) -----------------------------------------------------------------------

  /**
   * An `altChunk`, expanded at its place as Word expands it on open: a plain-text chunk's lines, or the package it holds
   * read one level down, in the story it stands in. One this package has no reader for, or under `altchunks: false`, raises
   * `altchunk.not_expanded` naming the chunk's part, its selector (WD 0.47, CR-012 section 22.2 (a)), with its content type.
   */
  private altChunk(chunk: wml.CTAltChunk, address: string, story: Story, sink: TextBlock[]): void {
    const part = related(story.part, chunk.id);
    if (!(part instanceof AlternativeFormatInputPart)) return;
    const read = this.options.altchunks ? this.trees.chunks.get(part) : undefined;
    if (read === undefined) {
      this.warn(new TextWarning(TextWarning.ALTCHUNK_NOT_EXPANDED, address, undefined, chunkContentType(part), part.partName.name));
      return;
    }
    const prefix = `${address}/altchunk:0`;
    const blocks = 'lines' in read ? read.lines.map((line, i) => paragraphBlock(story.kind, `${prefix}/${i}`, line))
      : this.nested(read.context, prefix, story.kind, part);
    const section = story.sections?.length ?? 0;
    for (const b of blocks) {
      b.section = section;
      sink.push(b);
    }
  }

  /**
   * A package read one level down, a chunk's: the same options, but none of its own chunks expanded (each raising
   * `altchunk.not_expanded`), and no metadata. Its addresses start `prefix/`, its warnings join this result's, and its
   * main story's blocks take `kind`. A warning naming a part names `from`, the chunk's part, since that is the part a host
   * can find (docx4j CR-070; CR-012 section 22.2).
   */
  private nested(context: TextContext, prefix: string, kind: TextStory, from: Part): TextBlock[] {
    const o = this.options.copy();
    o.embedded = false;
    o.altchunks = false;
    o.metadata = false;
    o.set('default_language', this.defaultLanguage);                   // this package's, not the chunk's own (CR-042)
    const x = new Extractor(context.trees, o, 'view', context.sibling());
    x.root = `${prefix}/`;
    x.isNested = true;
    x.sources = this.sources;
    const r = x.extract();
    for (const w of r.warnings) {
      this.warn(w.partName === undefined ? w : new TextWarning(w.kind, w.address, w.branch, w.contentType, from.partName.name, w.detail));
    }
    restory(r.blocks, kind);
    return [...r.blocks];
  }

  // --- bound values (REQ-509) -------------------------------------------------------------------

  /**
   * What Word shows for a control's bound value, where its binding resolves (docx4j CR-072, CR-012 section 27): not where
   * the value is empty and the control shows its placeholder, nor under `bindings: surface`. Undefined to read the surface.
   * Raises `sdt.binding_differs` where the two differ, the surface compared with the value as shown.
   */
  private bound(sdt: Control, address: string): string | undefined {
    const pr = sdt.sdtPr;
    if (this.trees.pkg === undefined || !pr || !showsText(pr)) return undefined;
    const { binding } = bindingOf(pr)!;
    // a store it names that could not be read: read as absent, the binding resolved by REQ-509's repair (CR-012 section 28, D3)
    const unread = this.trees.unreadStoreOf(binding);
    if (unread !== undefined) this.warn(new TextWarning(TextWarning.PART_NOT_READ, undefined, undefined, undefined, unread));
    const stored = this.trees.boundValue(binding, this.itemPath(binding.xpath));
    const value = stored === undefined ? undefined : shownValue(pr, stored, this.trees.documentLanguage ?? this.defaultLanguage);
    if (value === undefined) return undefined;
    const placeholder = showingPlaceholder(pr);
    if (value === '' && placeholder) return undefined;
    const surface = placeholder ? undefined : this.surfaceText(sdt);
    if (value !== surface) this.warn(new TextWarning(TextWarning.SDT_BINDING_DIFFERS, address));
    return this.options.bindings === 'surface' ? undefined : value;
  }

  /** The bound value the paragraph being read shows in place of its content; the one the cell being read shows. */
  private boundText: string | undefined;
  private boundCell: string | undefined;

  /**
   * A block-level or cell control's bound value as one paragraph, with the properties of the content's first.
   * `address` is the control's, for a block-level one (`sdt`, the block's `source`); a cell's, whose paragraph has its own
   * under it.
   */
  private boundParagraph(content: readonly unknown[], value: string, address: string, sdt: Control | undefined, story: Story, sink: TextBlock[], state: RunState): void {
    for (let i = 0; i < content.length; i++) {
      const p = unwrap(content[i]);
      if (typeOf(p) !== P || this.removes(content[i])) continue;
      this.boundText = value;
      try {
        const block = this.paragraph([p as wml.P], [sdt ? address : `${address}/${i}`], story, sink, state);
        if (sdt && block) block.source = sdt;
      } finally {
        this.boundText = undefined;
      }
      return;
    }
    const block = paragraphBlock(story.kind, address, value);
    block.section = story.sections?.length ?? 0;
    if (sdt) block.source = sdt;
    sink.push(block);
    this.flushIfOutsideTable(story, sink);
  }

  // --- bound controls round cells and other controls (REQ-509; section 27.4) ------------------------

  /**
   * Whether a bound control round more than one value's place, which Word reads only through a repair, is read as that leaves
   * it, its value in one cell or paragraph: where the package was loaded with `repair: 'word'` (docx4j's `repairLeavesValue`).
   * Where the stored text is the value already, or its node holds elements, Word keeps what the control holds.
   */
  private repairLeavesValue(sdt: Control, value: string): boolean {
    if (!this.trees.followsWordsRepair) return false;
    const { binding } = bindingOf(sdt.sdtPr)!;
    if (this.trees.boundNodeHasElements(binding, this.itemPath(binding.xpath))) return false;
    if (value === (showingPlaceholder(sdt.sdtPr) ? '' : this.surfaceText(sdt))) return false;
    this.repairFollowed = true;
    return true;
  }

  /** Whether this reading followed Word's repair of a bound control, which `repaired` then says. */
  private repairFollowed = false;

  /** The one cell being read of what a bound control holds, the others left out. */
  private onlyCell: BoundPlace | undefined;

  /** Reads what a bound control holds as its first cell alone, with the value in it. */
  private valueInOneCell(around: BoundPlace, value: string, read: () => void): void {
    const { onlyCell, boundCell } = this;
    this.onlyCell = around;
    this.boundCell = value;
    try {
      read();
    } finally {
      this.onlyCell = onlyCell;
      this.boundCell = boundCell;
    }
  }

  // --- repeating sections (REQ-509; section 27.5) ---------------------------------------------------

  /** The items being read that the document doesn't store, the outermost first: their bindings are for a node of their own. */
  private readonly repeatedItems: RepeatedItem[] = [];
  /** Members of a repeating section passed over, by identity. */
  private readonly passedOver = new Set<unknown>();
  private repeatBudget = REPEAT_BUDGET;

  /** An XPath as the item being read has it: rewritten to its node, as docx4j's generator rewrites a repeat's. */
  private itemPath(xpath: string | undefined): string | undefined {
    return xpath === undefined ? undefined : this.repeatedItems.reduce((path, item) => enhanceXPath(item.base, item.node, path), xpath);
  }

  /**
   * A `w15:repeatingSection`'s items as Word shows them: one for each node its binding selects. An item the document stores
   * is read as it is, its bindings being for its node already; for a node it stores none for, the first is read again, its
   * bindings rewritten to that node; an item past the last node isn't read. False, and nothing read, for any other control, a
   * binding that doesn't resolve, one that selects no node (Word leaves the items it has), and `bindings: surface`.
   */
  private repeated(sdt: Control, address: string, read: (items: Element[]) => void): boolean {
    const pr = sdt.sdtPr;
    const binding = bindingOf(pr)?.binding;
    if (this.trees.pkg === undefined || !binding || !holdsType(pr, 'repeatingSection')) return false;
    const path = this.itemPath(binding.xpath);
    if (path === undefined) return false;
    const base = repeatXPathBase(path);
    const nodes = this.trees.boundNodes(binding, base)?.length ?? 0;
    const content = sdtContentOf(sdt) ?? [];
    const items = content.filter((o) => isSdt(unwrap(o)) && !this.removes(o) && holdsType((unwrap(o) as Control).sdtPr, 'repeatingSectionItem')).map(unwrap);
    if (nodes === 0 || items.length === 0 || items.length === nodes) return false;
    this.warn(new TextWarning(TextWarning.SDT_BINDING_DIFFERS, address));
    if (this.options.bindings === 'surface') return false;

    this.without(items.slice(nodes), () => read(content));
    if (items.length > nodes) return true;
    const first = items[0];
    let size = 1;
    walk(first, 0, { item: () => { size++; return true; } });
    this.without(content.map(unwrap).filter((o) => o !== first), () => {
      for (let node = items.length + 1; node <= nodes; node++) {
        this.repeatBudget -= size;
        if (this.repeatBudget < 0) break;
        this.repeatedItems.push({ base, node });
        try {
          read(content);
        } finally {
          this.repeatedItems.pop();
        }
      }
    });
    return true;
  }

  /** Reads with these members of a container passed over. */
  private without(members: readonly unknown[], read: () => void): void {
    for (const o of members) this.passedOver.add(o);
    try {
      read();
    } finally {
      for (const o of members) this.passedOver.delete(o);
    }
  }

  /**
   * A control's surface in the view: its `w:t`, tabs and breaks, what the view removes left out, and of an
   * mc:AlternateContent the selected branch only, as the reading takes it (CR-013: every branch's text
   * made a surface no binding could match, and a false `sdt.binding_differs`).
   */
  private surfaceText(sdt: Control): string {
    let out = '';
    // every item, a branch's own included (a branch in a w:r holds w:t directly), goes through item()
    const item = (o: unknown): boolean => {
      if (this.removes(o)) return false;
      const name = nameOf(o);
      const v = unwrap(o);
      if (typeOf(v) === AC) {
        visit(selectedBranchOf(v as mce.AlternateContent));
        return false;
      }
      if (name === 't' && typeOf(v) === 'org_docx4j_wml.Text') out += String((v as wml.Text).value ?? '');
      else if (name === 'tab') out += '\t';
      else if (name === 'br' || name === 'cr') out += '\n';
      else if (name === 'sym') out += symbolOf(v as wml.R.Sym);       // a check box's, in a symbol font
      return name !== 'instrText';
    };
    const visit = (items: unknown[] | undefined): void => {
      for (const o of items ?? []) if (item(o)) walk(unwrap(o), 0, { item });
    };
    visit(sdtContentOf(sdt));
    return out;
  }

  // --- bookmarks, for REF under fields: update (REQ-506) -----------------------------------------

  private bookmark(item: unknown): void {
    if (this.fieldsOnly || (this.options.fields !== 'update' && !this.bookmarkTexts)) return;
    const v = unwrap(item) as { id?: unknown; name?: string };
    if (nameOf(item) === 'bookmarkStart') {
      if (v.id !== undefined && v.name !== undefined) this.openBookmarks.set(String(v.id), { name: v.name, text: '', paragraphEnded: false });
    } else if (v.id !== undefined) {
      const b = this.openBookmarks.get(String(v.id));
      this.openBookmarks.delete(String(v.id));
      if (b && this.bookmarkTexts) this.bookmarkTexts.set(b.name.toLowerCase(), b.text);
      else if (b) this.fields()?.setBookmark(b.name, b.text);
    }
  }

  private properties(block: TextBlock, p: wml.P): void {
    const own = this.viewPPr(p);
    block.bottomBorder = own?.pBdr?.bottom !== undefined;
    let effective: wml.PPr | undefined = own;
    if (this.resolver) {
      try {
        effective = this.resolver.getEffectivePPr(own);
      } catch {
        // not resolved: the paragraph's own properties
      }
    }
    if (!effective) return;
    const ind = effective.ind;
    if (ind) {
      block.indentLeft = twips(ind.left ?? ind.start);
      block.indentHanging = twips(ind.hanging);
      block.indentFirstLine = twips(ind.firstLine);
    }
    if (effective.jc?.val !== undefined) block.alignment = String(effective.jc.val);
    const level = effective.outlineLvl?.val;
    if (level !== undefined && level !== null) {
      const n = Number(level);
      if (n >= 0 && n <= 8) block.outlineLevel = n;                    // 9 is body text
    }
    if (effective.contextualSpacing !== undefined) block.contextualSpacing = on(effective.contextualSpacing);
    const directNumId = own?.numPr?.numId !== undefined;
    block.numbering = this.numbering(effective.numPr, directNumId, own?.pStyle?.val);
  }

  /**
   * A paragraph's numbering from its effective `w:numPr` and the numbering definitions; undefined for none,
   * for `w:numId` 0, and where Word gives the paragraph no number: a `w:numId` its style brought, whose
   * level belongs to another paragraph style (`Emulator.styleLinkedElsewhere`, the labels' rule, REQ-510).
   */
  private numbering(numPr: wml.PPrBase.NumPr | undefined, directNumId: boolean, pStyle: string | undefined): TextNumbering | undefined {
    const numIdValue = numPr?.numId?.val;
    if (numIdValue === undefined || numIdValue === null) return undefined;
    const numId = String(numIdValue);
    if (Number(numIdValue) === 0) return undefined;
    const emulator = this.numberingEmulator();
    const ilvlValue = numPr?.ilvl?.val;
    const ilvl = ilvlValue === undefined || ilvlValue === null ? 0 : Number(ilvlValue);
    let format: string | undefined;
    let text: string | undefined;
    let abstractNumId: string | undefined;
    let start = 1;
    const definitions = this.trees.numbering;
    try {
      if (emulator && !directNumId && emulator.styleLinkedElsewhere(numId, String(ilvl), pStyle)) return undefined;
      const list = definitions?.list(numId);
      abstractNumId = list?.abstractDefinition?.id;
      // the instance's level, its w:lvlOverride applied
      const level = list?.level(ilvl) ?? list?.abstractDefinition?.levels.get(String(ilvl));
      if (level) {
        format = level.numFmt === undefined ? (level.isBullet ? 'bullet' : undefined) : String(level.numFmt);
        text = level.lvlText;
        start = level.startValue + 1;
      }
    } catch {
      // the definitions could not be read
    }
    const numbering = new TextNumbering(numId, ilvl, format, text, start);
    numbering.abstractNumId = abstractNumId;
    return numbering;
  }

  /**
   * The numbering a numbered paragraph is counted by (`PackageTrees.numberingFor`): where the numbering part is absent or
   * cannot be read, Word's default definition, and `part.absent` or `part.not_read` naming the part, once (WD 0.76).
   */
  private numberingEmulator(): Emulator | undefined {
    const missing = this.trees.numberingMissing;
    if (missing !== undefined && this.trees.pkg !== undefined) {
      this.warn(new TextWarning(missing.kind === 'part.absent' ? TextWarning.PART_ABSENT : TextWarning.PART_NOT_READ,
        undefined, undefined, undefined, missing.partName));
    }
    return this.trees.numberingFor();
  }

  /**
   * The paragraph counted in its story's numbering state; undefined where it is not numbered. Where the changes are shown, a
   * deleted paragraph has its number in the original and any other the accepted one (REQ-510, CR-012 section 35).
   */
  private count(p: wml.P, story: Story): NumberingResult | undefined {
    const emulator = this.trees.emulator;
    if (this.trees.pkg === undefined || !emulator) return undefined;
    try {
      const pPr = this.viewPPr(p);
      return this.view === 'markup' && this.mode === 'view' ? emulator.getShownNumber(pPr, story.numbering())
        : emulator.getNumber(pPr, story.numbering());
    } catch {
      return undefined;
    }
  }

  // --- tables -----------------------------------------------------------------------------------

  private table(tbl: wml.Tbl, address: string, story: Story, sink: TextBlock[], state: RunState): void {
    const block = new TextBlock('TABLE', story.kind, address);
    this.consult('styles');
    block.section = story.sections?.length ?? 0;
    block.source = tbl;
    story.tableDepth++;
    const outer = story.cell;
    story.cell = new CellFrame(this, tbl);
    try {
      this.rows(tbl.content as Element[] | undefined, address, story, block, state);
    } finally {
      story.tableDepth--;
      story.cell = outer;
    }
    if (block.rows.length > 0) {
      this.record(tbl, address);
      sink.push(block);                                               // a table left with no rows goes (CR-043)
    }
    this.flushIfOutsideTable(story, sink);
  }

  private rows(items: Element[] | undefined, prefix: string, story: Story, table: TextBlock, state: RunState): void {
    if (!items) return;
    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      if (this.removes(item)) continue;
      const v = unwrap(item);
      const address = `${prefix}/${i}`;
      if (typeOf(v) === TR) {
        const tr = v as wml.Tr;
        if (this.onlyCell && tr !== this.onlyCell.row) continue;
        if (story.cell) story.cell.tr = tr;
        const row = new TextRow(address);
        const trPr = tr.trPr;
        let rowState = state;
        if (trPr) {
          for (const e of (trPr.cnfStyleOrDivIdOrGridBefore ?? []) as Element[]) {
            if (nameOf(e) === 'tblHeader') row.header = on(e.value as { val?: boolean });
          }
          if (this.view === 'markup' && this.mode === 'view') {
            if (trPr.ins) rowState = state.withRevision(revisionOf(trPr.ins, 'INSERTION'), false);
            if (trPr.del) rowState = state.withRevision(revisionOf(trPr.del, 'DELETION'), false);
          }
        }
        this.cells(tr.content as Element[] | undefined, address, story, row, rowState);
        table.rows.push(row);
      } else if (isSdt(v)) {
        const sdt = v as Control;
        const read = (items: Element[] | undefined): void => this.rows(items, address, story, table, state);
        if (this.repeated(sdt, address, read)) continue;
        // round a row the stored text is read, and the difference said; its value is shown only by Word's repair (REQ-509)
        const bound = this.onlyCell ? undefined : this.bound(sdt, address);
        const around = bound === undefined ? undefined : new BoundPlace(this, sdt);
        if (around?.cell && this.repairLeavesValue(sdt, bound!)) this.valueInOneCell(around, bound!, () => read(sdtContentOf(v)));
        else read(sdtContentOf(v));
      } else if (typeOf(v) === AC) {
        // a row-level mc:AlternateContent: its selected branch's rows, addressed from the element (CR-013)
        const ac = v as mce.AlternateContent;
        this.compareBranches(ac, address, story);
        this.rows(selectedBranchOf(ac), address, story, table, state);
      } else {
        const inner = blockItems(v);
        if (inner && typeOf(v) !== TC) this.rows(inner, address, story, table, state);
      }
    }
  }

  private cells(items: Element[] | undefined, prefix: string, story: Story, row: TextRow, state: RunState): void {
    if (!items) return;
    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      if (this.removes(item)) continue;
      const v = unwrap(item);
      const address = `${prefix}/${i}`;
      if (typeOf(v) === TC) {
        const tc = v as wml.Tc;
        const only = this.onlyCell !== undefined;
        if (only && tc !== this.onlyCell!.cell) continue;
        if (story.cell) story.cell.tc = tc;
        const cell = new TextCell(address);
        const tcPr = tc.tcPr;
        let cellState = state;
        if (tcPr) {
          const span = tcPr.gridSpan?.val;
          if (!only && span !== undefined && span !== null) cell.gridSpan = Number(span);
          if (!only && tcPr.vMerge !== undefined) {
            if (tcPr.vMerge.val === 'restart') cell.mergeRestart = true;
            else cell.mergeContinue = true;
          }
          if (this.view === 'markup' && this.mode === 'view') {
            if (tcPr.cellIns) cellState = state.withRevision(revisionOf(tcPr.cellIns, 'INSERTION'), false);
            if (tcPr.cellDel) cellState = state.withRevision(revisionOf(tcPr.cellDel, 'DELETION'), false);
          }
        }
        const bound = this.boundCell;
        this.boundCell = undefined;                                   // not a nested table's cells
        if (bound !== undefined) this.boundParagraph(tc.content ?? [], bound, address, undefined, story, cell.blocks, cellState);
        else this.blocks(tc.content as Element[] | undefined, address, story, cell.blocks, cellState);
        row.cells.push(cell);
      } else if (isSdt(v)) {
        const sdt = v as Control;
        const read = (): void => this.cells(sdtContentOf(v), address, story, row, state);
        const bound = this.onlyCell ? undefined : this.bound(sdt, address);
        const around = bound === undefined ? undefined : new BoundPlace(this, sdt);
        const outer = this.boundCell;
        if (around && !around.one && around.cell && this.repairLeavesValue(sdt, bound!)) {
          this.valueInOneCell(around, bound!, read);
        } else {
          if (around?.one) this.boundCell = bound;                    // its one cell's text; of several, the stored (REQ-509)
          try {
            read();
          } finally {
            this.boundCell = outer;
          }
        }
      } else if (typeOf(v) === AC) {
        // a cell-level mc:AlternateContent: its selected branch's cells, addressed from the element (CR-013)
        const ac = v as mce.AlternateContent;
        this.compareBranches(ac, address, story);
        this.cells(selectedBranchOf(ac), address, story, row, state);
      } else {
        const inner = blockItems(v);
        if (inner) this.cells(inner, address, story, row, state);
      }
    }
  }

  // --- run level --------------------------------------------------------------------------------

  private runs(items: Element[] | undefined, para: ParagraphState, state: RunState): void {
    if (!items) return;
    for (const item of items) {
      if (this.removes(item)) continue;
      const v = unwrap(item);
      const tn = typeOf(v);
      if (revisionHolder(item) !== undefined) {
        para.block.revisions++;
        this.runs(runItemsOfValue(v), para, this.holderState(item, state));
      } else if (tn === R) {
        this.run(v as wml.R, para, state);
      } else if (tn === AC) {
        const ac = v as mce.AlternateContent;
        this.compareBranches(ac, para.block.address, para.story);
        this.runs(selectedBranchOf(ac), para, state);
      } else if (isSdt(v) && this.unwraps(item)) {
        this.runs(sdtContentOf(v), para, state);
      } else if (isSdt(v)) {
        const sdt = v as wml.SdtRun;
        let bound = this.bound(sdt, para.block.address);
        // round other controls, what it holds is read (REQ-509)
        if (bound !== undefined && new LinkedPlace(sdt).controls && !this.repairLeavesValue(sdt, bound)) bound = undefined;
        if (bound !== undefined) {
          this.text(para, bound, false, state);
          continue;
        }
        const placeholder = showingPlaceholder(sdt.sdtPr);
        if (placeholder && !this.options.placeholders) continue;
        this.runs(sdtContentOf(v), para, placeholder ? state.withPlaceholder() : state);
      } else if (isBookmarkMarker(item)) {
        this.bookmark(item);
      } else if (tn === 'org_docx4j_wml.CTSimpleField') {
        this.simpleField(v as wml.CTSimpleField, para, state);
      } else if (isMath(v)) {
        if (!this.pairing) this.math(v as Obj, para, state);
      } else if (tn === 'org_docx4j_wml.P.Hyperlink') {
        const saved = para.link;
        const target = hyperlinkTarget(v as wml.P.Hyperlink, para.story);
        if (target !== undefined) para.link = target;
        try {
          this.runs((v as wml.P.Hyperlink).content as Element[] | undefined, para, state);
        } finally {
          para.link = saved;
        }
      } else {
        const inner = runItemsOfValue(v);
        if (inner) this.runs(inner, para, state);
      }
    }
  }

  private holderState(item: unknown, state: RunState): RunState {
    if (this.view === 'markup' && this.mode === 'view') {
      const tc = revisionHolder(item)!;
      return state.withRevision(revisionOf(tc, isInsertionName(nameOf(item)) ? 'INSERTION' : 'DELETION'), false);
    }
    return state.withRevision(undefined, true);
  }

  private run(r: wml.R, para: ParagraphState, state: RunState): void {
    if (this.pairing) {
      for (const item of (r.content ?? []) as Element[]) if (!this.removes(item)) this.pair(item, para, state);
      return;
    }
    if (this.fieldsOnly) {
      const hidden = !!r.rPr && this.isHiddenRun(r, para.pPr, para.cell);
      for (const item of (r.content ?? []) as Element[]) {
        const name = nameOf(item);
        if (this.removes(item)) continue;
        if (FIELD_ITEMS.has(name) || (name === 't' && inCode(para.story))) this.runItem(item, r, hidden, para, state);
      }
      return;
    }
    const hidden = this.isHiddenRun(r, para.pPr, para.cell);
    const before = textLength(para.block);
    const saved = para.format;
    para.format = this.formatOf(r, para.pPr, para.cell);
    try {
      for (const item of (r.content ?? []) as Element[]) if (!this.removes(item)) this.runItem(item, r, hidden, para, this.withField(item, para, state));
    } finally {
      para.format = saved;
    }
    if (textLength(para.block) > before) {
      const mono = isMonospace(this.runFont(r, para.pPr, para.cell));
      para.monospace = para.monospace === undefined ? mono : para.monospace && mono;
    }
  }

  /**
   * In `markup`, an item not deleted itself, of a field whose begin or end is: marked as that deletion is, since Accept All
   * takes the field whole (WD REQ-409; CR-002 section 79). docx4j `Extractor.withField`.
   */
  private withField(item: Element, para: ParagraphState, state: RunState): RunState {
    const { items } = para.story;
    if (this.view !== 'markup' || this.mode !== 'view' || state.revision !== undefined || !items) return state;
    const deletion = this.context.blockStarts(items, 'deletedWithTheirField', () => deletedWithTheirField(items)).get(item);
    return deletion ? state.withRevision(revisionOf(deletion, 'DELETION'), false) : state;
  }

  /** A run's item in `pairsIn`'s walk: its field characters, wherever `runItem` meets them. */
  private pair(item: Element, para: ParagraphState, state: RunState): void {
    const v = unwrap(item);
    switch (nameOf(item)) {
      case 'fldChar': {
        const type = (v as wml.FldChar).fldCharType;
        if (type === 'begin') this.pairing!.push(v as object);
        else if (type === 'end') this.pairing!.pop();
        this.fewestOpen = Math.min(this.fewestOpen, this.pairing!.length - (type === 'separate' ? 1 : 0));
        return;
      }
      case 'AlternateContent':
        for (const o of selectedBranchOf(v as mce.AlternateContent) ?? []) this.pair(o, para, state);
        return;
      case 'ruby':
        this.runs(((v as wml.CTRuby).rubyBase as { egRubyContent?: Element[] } | undefined)?.egRubyContent, para, state);
        return;
      default:
        if (typeOf(v) === R) this.run(v as wml.R, para, state);
    }
  }

  private runItem(item: Element, r: wml.R, hidden: boolean, para: ParagraphState, state: RunState): void {
    const v = unwrap(item);
    const name = nameOf(item);
    const source: ItemSource = { run: r, item };
    switch (name) {
      case 'fldChar': {
        const fc = v as wml.FldChar;
        const fields = para.story.fields;
        if (fc.fldCharType === 'begin') {
          if (this.hasNoEnd(fc, para.story)) {                          // no field; nor is any open round it, so no separate finds one
            this.warn(new TextWarning(TextWarning.FIELD_NO_END, para.block.address));
            return;
          }
          const f = new FieldState();
          f.locked = fc.fldLock === true;
          f.begin = fc;
          f.language = () => this.runLanguage(r, para.pPr, para.cell);
          f.codeBlock = para.block;
          f.codeStart = para.block.runs.length;
          if (!this.options.toc && this.options.fieldCodes) {
            f.floorParagraph = para;
            f.previousFloor = para.mergeFloor;
            para.mergeFloor = para.block.runs.length;
          }
          fields.unshift(f);
        } else if (fc.fldCharType === 'separate') {
          const f = fields[0];
          if (f?.begin) {                                              // not a simple field's
            f.separated = true;
            f.hiddenResult = isSetField(f.instr) || this.isOmitted(f.instr);
            f.link = fieldHyperlinkTarget(f.instr);
            if (!this.options.toc && !suppressed(para.story) && isTocField(f.instr)) {
              f.toc = true;
              para.toc = true;
              removeFieldCode(f, para);
              return;
            }
            const value = suppressed(para.story) ? undefined : this.update(f, para.story);
            if (value !== undefined) {
              this.computedText(f.instr, value, para, hidden, state);
              f.computed = value;                                      // the cached result that follows is not read
            }
          }
        } else if (fc.fldCharType === 'end') {
          const f = fields[0]?.begin ? fields.shift() : undefined;
          if (f) {
            // a field inside a computed field's cached result is not read, nor recorded
            if (suppressed(para.story, f)) return;
            if (f.toc || (!this.options.toc && isTocField(f.instr))) {
              if (!f.toc) removeFieldCode(f, para);
              para.toc = true;
              return;
            }
            if (!f.separated && !suppressed(para.story)) {
              const value = this.update(f, para.story);
              if (value !== undefined) {
                this.computedText(f.instr, value, para, hidden, state);
                f.computed = value;
              }
            }
            if (f.computed !== undefined) para.block.fields.push(new TextField(f.instr, f.computed, true));
            else if (this.isOmitted(f.instr)) para.block.fields.push(new TextField(f.instr, undefined));   // the omission is the rule: no warning
            else {
              this.endField(f.instr, f.separated ? f.result : undefined, para);
              this.warnOfError(f, para);
            }
            // a nested field's result, computed or else stored, is an operand of the outer's instruction (REQ-506)
            const outer = fields[0];
            if (outer && !outer.separated) outer.instr += FieldInstruction.asOperand(f.computed ?? f.result);
          }
        }
        return;
      }
      case 'instrText':
      case 'delInstrText': {
        if (name === 'delInstrText' && !state.kept && state.revision === undefined && this.view === 'accepted') return;
        const s = (v as wml.Text | undefined)?.value;
        if (s === undefined || s === null) return;
        if (!this.fieldsOnly && !inCode(para.story) && this.isTextCode(v, para.story)) {
          this.text(para, s, hidden, state, source);
          return;
        }
        // after the field's separate it is its stored result (Word writes a nested field's result so); before it the code,
        // which Word evaluates without its hidden text (docx4j CR-067 section 14.7)
        const f = para.story.fields[0];
        if (f?.separated) f.result += s;
        else if (f && !hidden) f.instr += s;
        if (this.options.fieldCodes && !suppressed(para.story)) this.addText(para, s, 'FIELD_CODE', hidden, state);
        return;
      }
      case 't':
        this.text(para, (v as wml.Text | undefined)?.value, hidden, state, source);
        return;
      case 'delText': {
        // the holder decides; outside one, the element: no text after Accept All (REQ-404)
        if (!state.kept && state.revision === undefined) {
          if (this.view === 'accepted') return;
          if (this.view === 'markup' && this.mode === 'view') state = state.withRevision(new TextRevision('DELETION', undefined, undefined), false);
        }
        this.text(para, (v as wml.DelText | undefined)?.value, hidden, state, source);
        return;
      }
      case 'tab':
      case 'ptab':
        this.text(para, '\t', hidden, state, source);
        return;
      case 'br':
      case 'cr': {
        // a line break in a field's code, as Word's own ADDRESSBLOCK format has
        const f = para.story.fields[0];
        if (f && !f.separated) f.instr += '\n';
        if (!this.fieldsOnly) this.text(para, '\n', hidden, state, source);
        return;
      }
      case 'noBreakHyphen':
        this.text(para, '\u2011', hidden, state, source);
        return;
      case 'softHyphen':
        this.text(para, '\u00AD', hidden, state, source);
        return;
      case 'sym': {
        this.text(para, symbolOf(v as wml.R.Sym | undefined), hidden, state, source);
        return;
      }
      case 'symEx':
        // Word's emoji (CR-040, WD REQ-601): in an mc:Choice Requires="w16se" whose Fallback holds the character as
        // text, or a run's own child (a program's form, and the resolving load's); docx4j's `case "symEx"`
        if (isSymEx(item)) this.text(para, symExText(v as { _char?: string }), hidden, state, source);
        return;
      case 'footnoteReference':
      case 'endnoteReference': {
        // in a computed field's cached result, a copy of a reference: neither written nor numbered
        if (inCode(para.story) || suppressed(para.story)) return;
        const foot = name === 'footnoteReference';
        const ref = v as wml.CTFtnEdnRef;
        const id = ref.id === undefined || ref.id === null ? '' : String(ref.id);
        const run = new TextRun('NOTE_REFERENCE', '', state.revision);
        run.hidden = hidden;
        run.noteType = foot ? 'footnote' : 'endnote';
        run.noteId = id;
        run.source = { run: r, paragraph: para.p };
        if (!(hidden && !this.options.hidden)) {
          // a reference carrying a custom mark is given no number (REQ-503); its note is still read
          run.noteNumber = this.context.noteNumber(run.noteType, id, ref.customMarkFollows === true);
        }
        para.block.runs.push(run);
        return;
      }
      case 'footnoteRef':
      case 'endnoteRef': {
        if (para.story.noteType === undefined) return;
        const run = new TextRun('NOTE_MARK', '', state.revision);
        run.noteType = para.story.noteType;
        run.noteNumber = para.story.noteNumber;
        run.noteId = para.story.noteId;
        para.block.runs.push(run);
        return;
      }
      case 'commentReference': {
        if (!this.commentsIncluded() || inCode(para.story) || suppressed(para.story)) return;
        const id = (v as wml.R.CommentReference).id;
        if (this.plan?.removesComment(id)) return;                    // gone with the revision it was on
        const run = new TextRun('COMMENT_REFERENCE', '', state.revision);
        run.hidden = hidden;
        run.commentId = id === undefined || id === null ? '' : String(id);
        run.source = { run: r, paragraph: para.p };
        para.block.runs.push(run);
        return;
      }
      case 'drawing':
      case 'pict':
      case 'object':
        if (!inCode(para.story) && !suppressed(para.story) && !(hidden && !this.options.hidden)) this.anchored(v, para, state);
        return;
      case 'lastRenderedPageBreak': {
        if (para.story.kind !== 'MAIN' || inCode(para.story) || (hidden && !this.options.hidden)) return;
        if (suppressed(para.story)) return;
        const run = new TextRun('PAGE_MARKER', '', state.revision);
        run.pageNumber = ++this.context.pageMarkers + 1;
        para.block.runs.push(run);
        return;
      }
      case 'AlternateContent': {
        const ac = v as mce.AlternateContent;
        this.compareBranches(ac, para.block.address, para.story);
        for (const o of selectedBranchOf(ac) ?? []) this.runItem(o, r, hidden, para, state);
        return;
      }
      case 'ruby': {
        const base = (v as wml.CTRuby).rubyBase as { egRubyContent?: Element[] } | undefined;
        this.runs(base?.egRubyContent, para, state);
        return;
      }
      default:
        // a run within a run (w:r in m:r, a ruby base's) or nothing that is text
        if (typeOf(v) === R) this.run(v as wml.R, para, state);
    }
  }

  /** Document text: a field's code where a field is in its code (shown only under `field_codes`), else text. Whether the text has it. */
  private text(para: ParagraphState, s: string | undefined | null, hidden: boolean, state: RunState, source?: ItemSource): boolean {
    if (s === undefined || s === null || s === '') return false;
    if (inCode(para.story)) {
      // a nested field's stored result, in the outer's code: the nested field's, for the outer's instruction
      const f = para.story.fields[0]!;
      if (f.separated && f.computed === undefined) f.result += s;
      if (this.options.fieldCodes) this.addText(para, s, 'FIELD_CODE', hidden, state);
      return false;
    }
    if (suppressed(para.story)) return false;
    if (para.story.fields.some((f) => f.hiddenResult)) return false;   // a SET's stored value: never shown
    const shown = !hidden || this.options.hidden;
    if (shown) {
      for (const f of para.story.fields) f.addResult(s, state.revision);
      for (const b of this.openBookmarks.values()) {
        if (b.paragraphEnded && b.text.length > 0) b.text += '\n';
        b.paragraphEnded = false;
        b.text += s;
      }
    }
    this.addText(para, s, 'TEXT', hidden, state, source);
    return shown;
  }

  /** A field's result computed here, and its warnings (REQ-529) where it is in the text, not an operand of another field. */
  private computedText(instr: string, value: string, para: ParagraphState, hidden: boolean, state: RunState): void {
    if (!this.text(para, value, hidden, state)) return;
    const word = this.wordShows;
    if (word !== undefined) this.warn(new TextWarning(TextWarning.FIELD_DIFFERS_FROM_WORD, para.block.address, undefined, undefined, undefined, word));
    if (isFieldError(instr, value)) this.warn(new TextWarning(TextWarning.FIELD_ERROR_RESULT, para.block.address));
  }

  /** The warning of a stored result that is one of Word's error messages, as either side of the tracked changes in it has it (REQ-529). */
  private warnOfError(f: FieldState, para: ParagraphState): void {
    if (inCode(para.story) || !(isFieldError(f.instr, f.before) || isFieldError(f.instr, f.after))) return;
    this.warn(new TextWarning(TextWarning.FIELD_ERROR_RESULT, para.block.address));
  }

  private addText(para: ParagraphState, s: string, kind: TextRunKind, hidden: boolean, state: RunState, source?: ItemSource): void {
    const run = new TextRun(kind, s, state.revision);
    run.hidden = hidden;
    run.placeholder = state.placeholder;
    if (kind === 'TEXT') {
      if (para.format) run.copyFormat(para.format);
      run.link = linkOf(para);
      run.math = para.math;
      run.displayMath = para.displayMath;
      if (source) {
        run.source = { run: source.run, paragraph: para.p };
        const span = para.officeSpan(source.item);
        // an item of a repeat read again is in no paragraph's text (section 27.5)
        if (span !== undefined && span.length === s.length && this.repeatedItems.length === 0) run.officeOffset = span.offset;
      }
    }
    const runs = para.block.runs;
    if (runs.length > para.mergeFloor && !run.math) {
      const last = runs[runs.length - 1]!;
      // one run as long as its text and Paragraph.text's agree character for character (CR-012 section 4.4)
      const contiguous = last.officeOffset === undefined ? run.officeOffset === undefined
        : run.officeOffset === last.officeOffset + last.text.length && last.source?.paragraph === run.source?.paragraph;
      if (last.kind === kind && last.hidden === hidden && last.placeholder === state.placeholder
        && sameRevision(last.revision, state.revision) && last.sameFormat(run) && contiguous) {
        const merged = new TextRun(kind, last.text + s, last.revision);
        merged.hidden = hidden;
        merged.placeholder = last.placeholder;
        merged.copyFormat(last);
        merged.officeOffset = last.officeOffset;
        merged.source = last.source;
        runs[runs.length - 1] = merged;
        return;
      }
    }
    runs.push(run);
  }

  // --- the fields recomputed (REQ-506) -----------------------------------------------------------

  /** What fields are computed from, made as the first is met; undefined for content with no package. */
  private fields(): FieldContext | undefined {
    const { context, trees } = this;
    if (context.fields || !trees.pkg) return context.fields;
    return context.fieldsOver(() => {
      // the bookmarks' texts from a reading with the cached results, since a REF may come before its bookmark
      const o = this.options.copy();
      o.fields = 'cached';
      o.altchunks = false;
      const first = new Extractor(trees, o, this.mode, context.sibling());
      first.isNested = true;                                           // no metadata
      first.bookmarkTexts = new Map();
      first.extract();
      return new FieldContext({
        properties: trees.propertiesParts,
        settings: trees.settings,
        content: (trees.main?.document.body as { content?: Element[] } | undefined)?.content,
        resolver: trees.resolver,
        documentLanguage: trees.documentLanguage,
        zone: trees.pkg!.dateTimeZone,
      }, first.bookmarkTexts);
    });
  }

  /** A field's result as Word's update has it, or undefined where it keeps its cached one. */
  private update(f: FieldState, story: Story): string | undefined {
    this.wordShows = undefined;
    if (this.options.fields !== 'update') return this.symbolField(f.instr);
    if (f.locked) return undefined;
    if (f.begin?.ffData && /^FORMTEXT/i.test(f.instr.trim())) return this.formText(f.begin.ffData);
    return this.computed(f.instr, story, f.begin, f.language);
  }

  private computed(instr: string, story: Story, node: object | undefined, language: (() => string | undefined) | undefined): string | undefined {
    const fields = this.fields();
    const value = fields && computeField(instr, fields, {
      node,
      inMainStory: story.part === undefined || story.part === (this.trees.main?.part as unknown),
      section: story.sections && story.sections.length + 1,
      ...(language && { language }),
      defaultLanguage: this.defaultLanguage,
      needs: (role) => this.consult(role),
    });
    this.wordShows = fields?.wordShows;
    return value;
  }

  /** A SYMBOL's character, which is content, as a `w:sym`'s is, and which Word never stores: given in every mode. */
  private symbolField(instr: string): string | undefined {
    const instruction = FieldInstruction.parse(instr);
    return instruction.name === 'SYMBOL' ? symbolFieldText(instruction) : undefined;
  }

  /** Under `fields: cached`, a list number (LISTNUM, AUTONUM, AUTONUMLGL, AUTONUMOUT): Word stores none, and what is stored is stale. */
  private isOmitted(instr: string): boolean {
    return this.options.fields !== 'update' && isListNumber(FieldInstruction.parse(instr).name);
  }

  /** The language in effect on a run: its own, its styles', the document's defaults'. */
  private runLanguage(r: wml.R, pPr: wml.PPr | undefined, cell: CellContext | undefined): string | undefined {
    const own = this.viewRPr(r);
    return langOf(own?.lang) ?? langOf(this.styleRPr(own?.rStyle?.val, pPr, cell)?.lang);
  }

  /**
   * A FORMTEXT's result, as Word's update has it: its default text, or five en spaces where it has none, in place of what
   * was typed. In a document protected for filling in forms what was typed is kept, and so it is by a text input of another
   * type or with a format, which nobody has measured.
   */
  private formText(ffData: wml.CTFFData): string | undefined {
    const protection = this.trees.settings?.documentProtection;
    if (protection?.edit === 'forms' && protection.enforcement === true) return undefined;
    const input = ((ffData.nameOrEnabledOrCalcOnExit ?? []) as Element[]).filter((e) => nameOf(e) === 'textInput').pop()?.value as wml.CTFFTextInput | undefined;
    if (!input || (input.type?.val ?? 'regular') !== 'regular' || input.format?.val) return undefined;
    return input._default?.val || EMPTY_FORM_FIELD;
  }

  private endField(instr: string, result: string | undefined, para: ParagraphState): void {
    para.block.fields.push(new TextField(instr, result));
    if (result === undefined) this.warn(new TextWarning(TextWarning.FIELD_NO_RESULT, para.block.address));
  }

  private simpleField(field: wml.CTSimpleField, para: ParagraphState, state: RunState): void {
    if (this.pairing) {
      this.pairSimple(field, para, state);
      return;
    }
    if (suppressed(para.story)) {                                    // inside a computed field's cached result
      this.passBy(field, para, state, false);                        // and read, should that field end in it
      return;
    }
    const instr = field.instr ?? '';
    if (!this.options.toc && isTocField(instr)) {
      para.toc = true;                                               // a table of contents left out (D12)
      this.passBy(field, para, state);
      return;
    }
    if (this.options.fieldCodes && !inCode(para.story)) this.addText(para, instr, 'FIELD_CODE', false, state);
    if (!inCode(para.story)) {
      if (this.isOmitted(instr)) {
        para.block.fields.push(new TextField(instr, undefined));
        this.passBy(field, para, state);
        return;
      }
      this.wordShows = undefined;
      const first = firstRun(field.content as Element[] | undefined);
      const value = this.options.fields !== 'update' ? this.symbolField(instr)
        : field.fldLock === true ? undefined
          : this.computed(instr, para.story, field, first && (() => this.runLanguage(first, para.pPr, para.cell)));
      if (value !== undefined) {
        this.computedText(instr, value, para, false, state);
        para.block.fields.push(new TextField(instr, value, true));
        this.passBy(field, para, state);
        return;
      }
    }
    if (isSetField(instr)) {
      // a SET's stored value is never shown (REQ-505), in this form as in the complex one (FieldState.hiddenResult)
      const unseen = new FieldState();
      unseen.hiddenResult = true;
      this.readInto(unseen, field.content as Element[] | undefined, para, state);
      const stored = (field.content?.length ?? 0) > 0;
      para.block.fields.push(new TextField(instr, stored ? '' : undefined));
      if (!stored) this.warn(new TextWarning(TextWarning.FIELD_NO_RESULT, para.block.address));
      return;
    }
    const before = para.block.runs.length;
    const capture = new FieldState();
    capture.instr = instr;
    capture.link = fieldHyperlinkTarget(instr);
    this.readInto(capture, field.content as Element[] | undefined, para, state);
    const hasResult = capture.result !== '' || para.block.runs.length > before;
    para.block.fields.push(new TextField(instr, hasResult ? capture.result : undefined));
    if (!hasResult) this.warn(new TextWarning(TextWarning.FIELD_NO_RESULT, para.block.address));
    this.warnOfError(capture, para);
  }

  /**
   * A simple field's content that isn't read: a table of contents left out, or a stored result where another is shown. A
   * complex field may begin, separate or end in it all the same, and one whose `end` was never met would hide the rest of the
   * story (CR-012 section 36.10; docx4j-python's `_pass_by`), so such content is gone through for its field characters, and
   * shows nothing. `hides` is false where a computed field round it is what hides it: what follows that field's `end` is read.
   */
  private passBy(field: wml.CTSimpleField, para: ParagraphState, state: RunState, hides = true): void {
    if (!this.pairingOf(para.story)?.crossed.has(field)) return;
    const capture = new FieldState();
    if (hides) capture.computed = '';
    capture.around = new Set(para.story.fields);
    this.readInto(capture, field.content as Element[] | undefined, para, state);
  }

  /** A simple field in `pairsIn`'s walk: its content's field characters, and whether another field crosses it. */
  private pairSimple(field: wml.CTSimpleField, para: ParagraphState, state: RunState): void {
    const open = this.pairing!.length;
    const before = this.fewestOpen;
    this.fewestOpen = open;
    this.runs(field.content as Element[] | undefined, para, state);
    if (this.fewestOpen < open || this.pairing!.length !== open) this.crossed.add(field);
    this.fewestOpen = Math.min(before, this.fewestOpen);
  }

  /** A simple field's content, read as its result; its text. */
  private readInto(capture: FieldState, content: Element[] | undefined, para: ParagraphState, state: RunState): void {
    capture.separated = true;
    para.story.fields.push(capture);
    try {
      this.runs(content, para, state);
    } finally {
      const fields = para.story.fields;
      const at = fields.lastIndexOf(capture);
      if (at >= 0) fields.splice(at, 1);
    }
  }

  // --- math (REQ-604) ---------------------------------------------------------------------------

  /**
   * An equation as LaTeX, `$...$` (`$$...$$` for an `m:oMathPara`), by `OmmlToLatex` in the view; one outside the
   * converter's subset is its `m:t` text in document order inside the delimiters, as REQ-604 has it. In markup, an
   * equation with tracked changes is its Reject All form deleted and its Accept All form inserted, each as the plan
   * for that view leaves it.
   */
  private math(v: Obj, para: ParagraphState, state: RunState): void {
    const display = typeOf(v) === 'org_docx4j_math.CTOMathPara';
    const savedMath = para.math;
    const savedDisplay = para.displayMath;
    para.math = true;
    para.displayMath = display;
    try {
      this.mathText(v, display, para, state);
    } finally {
      para.math = savedMath;
      para.displayMath = savedDisplay;
    }
  }

  private mathText(v: Obj, display: boolean, para: ParagraphState, state: RunState): void {
    if (this.view === 'markup' && this.mode === 'view') {
      const revisions = mathRevisions(v);
      if (revisions[0] !== undefined || revisions[1] !== undefined) {
        const original = this.context.plan(false);
        const accepted = this.context.plan(true);
        const before = latexOf(v, (o) => !original.removes(o));
        const after = latexOf(v, (o) => !accepted.removes(o));
        if (before !== after) {
          if (before !== '') this.text(para, delimit(before, display), false, state.withRevision(revisions[0] ?? new TextRevision('DELETION', undefined, undefined), false));
          if (after !== '') this.text(para, delimit(after, display), false, state.withRevision(revisions[1] ?? new TextRevision('INSERTION', undefined, undefined), false));
          return;
        }
        if (after !== '') this.text(para, delimit(after, display), false, state);
        return;
      }
    }
    const text = latexOf(v, (o) => this.keepMathInView(o));
    if (text !== '') this.text(para, delimit(text, display), false, state);
  }

  /** The view's rule for an equation's list members: what the plan removes goes; without a plan, a revision by its type. */
  private keepMathInView(o: unknown): boolean {
    if (this.removes(o)) return false;
    if (this.mode !== 'planless' || this.view === 'markup') return true;
    const ins = mathRevisionType(o);
    return ins === undefined || ins === (this.view === 'accepted');
  }

  // --- what a run anchors: text boxes (REQ-518), WordArt, pictures (REQ-514), objects (REQ-512) ---

  /**
   * What a run's drawing, picture or object holds, in document order, branches selected: text boxes and
   * WordArt to follow the paragraph; pictures and objects as runs where they are. A chart or SmartArt
   * contributes nothing until CR-012 phase 5c.
   */
  private anchored(v: unknown, para: ParagraphState, state: RunState): void {
    const visitor: Visitor = {
      enter: (value) => {
        switch (value.TYPE_NAME) {
          case 'org_docx4j_wml.CTTxbxContent':
            if (this.options.textBoxes) para.story.pending.push(new Box(value as wml.CTTxbxContent, `${para.address}/textbox:${para.boxes++}`));
            return false;
          case AC: {
            const ac = value as unknown as mce.AlternateContent;
            this.compareBranches(ac, para.block.address, para.story);
            for (const o of selectedBranchOf(ac) ?? []) walk(unwrap(o), 1, visitor);
            return false;
          }
          case 'org_docx4j_wml.CTObject':
            this.object(value as wml.CTObject, para, state);
            return false;
          case 'org_docx4j_wml.CTControl':
            objectRun(para, undefined, state);
            return false;
          case 'org_docx4j_dml_wordprocessingDrawing.Inline':
          case 'org_docx4j_dml_wordprocessingDrawing.Anchor':
            return this.graphic(value, para, state);
          case 'org_docx4j_dml_picture.Pic': {
            const pic = value as { nvPicPr?: { cNvPr?: NonVisual } };
            this.image(pic.nvPicPr?.cNvPr, blipPart(value, para), false, value, para, state);
            return false;
          }
          case 'org_docx4j_vml.CTShape':
            return this.vmlShape(value, para, state);
          default:
            return true;
        }
      },
    };
    walk(v, 0, visitor);
  }

  /** A `wp:inline` or `wp:anchor`: a chart, SmartArt, a picture, or a shape to walk into. */
  private graphic(anchor: Obj, para: ParagraphState, state: RunState): boolean {
    const graphic = anchor.graphic as { graphicData?: { any?: unknown[]; uri?: string } } | undefined;
    const docPr = anchor.docPr as NonVisual | undefined;
    if (!graphic?.graphicData) return false;
    const uri = graphic.graphicData.uri ?? '';
    // a chart (c:chart, cx:chart): CR-012 phase 5c
    if (uri === 'http://schemas.openxmlformats.org/drawingml/2006/chart' || uri.startsWith('http://schemas.microsoft.com/office/drawing/2014/chartex')) return false;
    for (const o of graphic.graphicData.any ?? []) {
      const v = unwrap(o);
      const tn = typeOf(v);
      if (tn === 'org_docx4j_dml_chart.CTRelId' || tn === 'org_docx4j_com_microsoft_schemas_office_drawing_x2014_chartex.CTRelId') return false;
      if (tn === 'org_docx4j_dml_diagram.CTRelIds') {
        if (this.options.smartart) this.smartArt(related(para.story.part, (v as { dm?: string }).dm), para);
        return false;
      }
      if (tn === 'org_docx4j_dml_picture.Pic') {
        this.image(docPr, blipPart(v as Obj, para), false, anchor, para, state);
        return false;
      }
    }
    return true;                                                     // a shape, group or canvas: its text boxes and pictures
  }

  /** SmartArt, by its data part: to follow the paragraph, or `content.not_read` where the relationship names another kind of part. */
  private smartArt(dm: Part | undefined, para: ParagraphState): void {
    if (dm instanceof DiagramDataPart) para.story.pending.push(new SmartArt(dm, `${para.address}/smartart:${para.smartArts++}`));
    else if (dm !== undefined) this.warn(new TextWarning(TextWarning.CONTENT_NOT_READ, para.address, undefined, undefined, dm.partName.name));
  }

  /** A VML shape: legacy WordArt, a picture, or a shape to walk into for its text box. */
  private vmlShape(shape: Obj, para: ParagraphState, state: RunState): boolean {
    let imageData: { id?: string } | undefined;
    for (const e of (shape.pathOrFormulasOrHandles ?? []) as Element[]) {
      const v = unwrap(e);
      const tn = typeOf(v);
      if (tn === 'org_docx4j_vml.CTTextPath') {
        const s = (v as { string?: string }).string;
        if (s !== undefined && s !== '') {
          if (this.options.textBoxes) para.story.pending.push(new WordArt(s, `${para.address}/textbox:${para.boxes++}`, shape));
          return false;
        }
      } else if (tn === 'org_docx4j_vml.CTImageData') {
        imageData = v as { id?: string };
      }
    }
    if (imageData) {
      this.imageOf(shape.alt as string | undefined, undefined, undefined, false, true, related(para.story.part, imageData.id), shape, para, state);
    }
    return true;
  }

  /** A `w:object`: an object run with its ProgID (REQ-512); its package is read under `embedded: true`, phase 5d. */
  private object(object: wml.CTObject, para: ParagraphState, state: RunState): void {
    if (object.control) {
      objectRun(para, undefined, state);
      return;
    }
    for (const o of (object.anyAndAny ?? []) as unknown[]) {
      const v = unwrap(o);
      const tn = typeOf(v);
      if (tn === 'org_docx4j_vml_officedrawing.CTOLEObject') {
        objectRun(para, (v as { progID?: string }).progID, state);
        return;
      }
      if (tn === 'org_docx4j_wml.CTControl') {
        objectRun(para, undefined, state);
        return;
      }
    }
  }

  /**
   * A DrawingML picture: its `wp:docPr` (or a nested picture's `pic:cNvPr`). `descr` and `title` are the
   * schema's default, `''`, where the element doesn't give them, as docx4j's JAXB getters read them (CR-012
   * section 20).
   */
  private image(nv: NonVisual | undefined, part: Part | undefined, vml: boolean, source: object, para: ParagraphState, state: RunState): void {
    this.imageOf(nv ? nv.descr ?? '' : undefined, nv?.name, nv ? nv.title ?? '' : undefined, decorative(nv), vml, part, source, para, state);
  }

  private imageOf(descr: string | undefined, name: string | undefined, title: string | undefined, isDecorative: boolean, vml: boolean,
    part: Part | undefined, source: object, para: ParagraphState, state: RunState): void {
    const image = new TextImage(descr, name, title, isDecorative, vml, part, source);
    const run = new TextRun('IMAGE', '', state.revision);
    run.image = image;
    try {
      run.description = this.options.imageDescriber(image);
    } catch {
      this.warn(new TextWarning(TextWarning.IMAGE_NOT_DESCRIBED, para.block.address, undefined, undefined, part?.partName.name));
    }
    run.placeholder = state.placeholder;
    para.block.runs.push(run);
  }

  // --- markup compatibility: REQ-307 ------------------------------------------------------------

  /**
   * `mce.branches_differ` (REQ-307): where the selected branch and another both hold text, and the texts
   * differ after REQ-1201's normalisation. A branch's text is every `w:t`, `m:t` and `a:t` in it, whatever
   * the view and hidden or not, as docx4j reads it: a comparison made at load knows no view, and a branch
   * that differs only in hidden or deleted text is one an agent should hear of (Jason, 2026-10-21, for WD
   * 0.29; CR-012 section 15.6). `mce.nothing_selected` (REQ-305): where the element has Choices and nothing is selected.
   */
  private compareBranches(ac: mce.AlternateContent, address: string, story: Story): void {
    if (!this.options.warnings || this.fieldsOnly) return;
    const selected = selectedBranchOf(ac, { onNothingSelected: ({ namespaces }) => this.nothingSelected(address, story.part, namespaces) });
    if (selected === undefined) return;
    const mine = branchText(selected);
    if (mine === '') return;
    const branches: { any?: unknown[]; requires?: string }[] = [...(ac.choice ?? [])];
    if (ac.fallback) branches.push(ac.fallback);
    for (const other of branches) {
      if ((other.any ?? []) === selected) continue;
      const theirs = branchText(other.any ?? []);
      if (theirs !== '' && theirs !== mine) {
        const chosen = (ac.choice ?? []).find((c) => (c.any ?? []) === selected);
        const branch = chosen ? `mc:Choice Requires="${chosen.requires}"` : 'mc:Fallback';
        this.warn(new TextWarning(TextWarning.MCE_BRANCHES_DIFFER, address, branch));
        return;
      }
    }
  }

  /** `mce.nothing_selected`, its selector the part and its `detail` the namespaces (REQ-801). */
  private nothingSelected(address: string | undefined, part: Part | undefined, namespaces: readonly string[]): void {
    this.warn(new TextWarning(TextWarning.MCE_NOTHING_SELECTED, address, undefined, undefined, part?.partName.name, namespaces.join(' ')));
  }

  /**
   * What the walk can't meet, from the warnings the load's passes recorded on each part this reading took, none with an address:
   * `mce.nothing_selected` for an element a resolving load took out or one at a part's root (CR-029 section 3.5);
   * `mce.undeclared_prefix` (REQ-323, CR-030), on a story part or the styles, numbering or settings part the reading consults;
   * and `part.unexpected_root` (REQ-320, CR-028 D11).
   */
  private partWarningsUnmet(): void {
    if (!this.options.warnings || this.fieldsOnly) return;
    const main = this.trees.main?.part;
    const consulted = [main?.styleDefinitionsPart, main?.numberingDefinitionsPart, main?.documentSettingsPart];
    for (const part of [...this.storyParts, ...consulted]) {
      if (!part) continue;
      for (const w of (part as { warnings?: readonly PartWarning[] }).warnings ?? []) {
        if (w.code === 'mce.nothing_selected' && (w.removed || w.root)) this.nothingSelected(undefined, part as Part, w.namespaces);
        else if (w.code === 'mce.undeclared_prefix') this.warn(new TextWarning(TextWarning.MCE_UNDECLARED_PREFIX, undefined, undefined, undefined, part.partName.name, w.prefixes.join(' ')));
        else if (w.code === 'part.unexpected_root') this.warn(new TextWarning(TextWarning.PART_UNEXPECTED_ROOT, undefined, undefined, undefined, w.partName, w.root));
      }
    }
  }

  /**
   * A story part the reading takes that could not be read: none of its text, and `content.not_read` naming it (REQ-801),
   * at the story's address prefix for a header or footer; docx4j's `storyContent` (`4fdd80063`).
   */
  private storyRead(part: Part | undefined, address?: string): void {
    if (part && this.trees.unreadable.has(part)) {
      this.warn(new TextWarning(TextWarning.CONTENT_NOT_READ, address, undefined, undefined, part.partName.name));
    }
  }

  warn(w: TextWarning): void {
    if (this.warned.has(w.key)) return;
    this.warned.add(w.key);
    this.warnings.push(w);
  }

  // --- headers and footers by section (REQ-502) ---------------------------------------------------

  private sectionsWithHeaders(sections: (wml.SectPr | undefined)[], mainBlocks: TextBlock[], headers: boolean, footers: boolean, out: TextBlock[]): void {
    this.consult('settings');
    const evenAndOdd = on(this.trees.settings?.evenAndOddHeaders);
    const emitted = new Set<string>();
    const lastHeader = new Map<string, string>();
    const lastFooter = new Map<string, string>();
    let b = 0;
    for (let s = 0; s < sections.length; s++) {
      const sectPr = sections[s];
      let titlePg = false;
      if (sectPr) {
        for (const ref of (sectPr.egHdrFtrReferences ?? []) as unknown[]) {
          const v = unwrap(ref) as { TYPE_NAME?: string; type?: string; id?: string };
          if (v.TYPE_NAME === 'org_docx4j_wml.HeaderReference' && v.type !== undefined && v.id !== undefined) lastHeader.set(v.type, v.id);
          else if (v.TYPE_NAME === 'org_docx4j_wml.FooterReference' && v.type !== undefined && v.id !== undefined) lastFooter.set(v.type, v.id);
        }
        titlePg = on(sectPr.titlePg);
      }
      const shown: string[] = [];
      if (titlePg) shown.push('first');
      shown.push('default');
      if (evenAndOdd) shown.push('even');
      if (headers) for (const type of shown) this.headerOrFooter(lastHeader.get(type), 'HEADER', emitted, out);
      while (b < mainBlocks.length && mainBlocks[b]!.section <= s) out.push(mainBlocks[b++]!);
      if (s === sections.length - 1) while (b < mainBlocks.length) out.push(mainBlocks[b++]!);
      if (footers) for (const type of shown) this.headerOrFooter(lastFooter.get(type), 'FOOTER', emitted, out);
    }
  }

  private headerOrFooter(rId: string | undefined, kind: 'HEADER' | 'FOOTER', emitted: Set<string>, out: TextBlock[]): void {
    if (rId === undefined || emitted.has(rId)) return;
    emitted.add(rId);
    const main = this.trees.main;
    const part = main ? related(main.part, rId) : undefined;
    const prefix = `${this.root}${kind === 'HEADER' ? 'header:' : 'footer:'}${rId}`;
    this.storyRead(part, prefix);
    const content = part ? this.trees.headersAndFooters.get(part) : undefined;
    if (!content) return;
    const story = new Story(this, kind, prefix, part);
    this.blocks(blockItems(content), prefix, story, out);
  }

  /** A header or footer part's content as its own story (`Texts.of(headerPart)`). */
  headerOrFooterPart(part: Part, kind: 'HEADER' | 'FOOTER', rId: string): TextResult {
    // read alone, a part that could not be read throws why, as the main part does (CR-012 section 25, D1)
    if (this.trees.unreadable.has(part)) throw this.trees.unreadable.get(part);
    const out: TextBlock[] = [];
    const content = this.trees.headersAndFooters.get(part);
    const prefix = `${this.root}${kind === 'HEADER' ? 'header:' : 'footer:'}${rId}`;
    if (content) this.blocks(blockItems(content), prefix, new Story(this, kind, prefix, part), out);
    return new TextResult(out, new Map(), this.warnings, { [TextResult.FIELDS_UPDATE_ON_OPEN]: this.fieldsUpdateOnOpen() }, this.options);
  }

  // --- notes (REQ-503) ------------------------------------------------------------------------

  private notes(type: NoteType, out: TextBlock[]): void {
    this.storyRead(type === 'footnote' ? this.trees.main?.part.footnotesPart : this.trees.main?.part.endnotesPart);
    const holder = type === 'footnote' ? this.trees.footnotes : this.trees.endnotes;
    const numbers = type === 'footnote' ? this.context.footnotes : this.context.endnotes;
    if (!holder || numbers.size === 0) return;
    const notes = ((type === 'footnote' ? (holder.tree as wml.CTFootnotes).footnote : (holder.tree as wml.CTEndnotes).endnote) ?? []) as wml.CTFtnEdn[];
    const byId = new Map<string, wml.CTFtnEdn>();
    for (const note of notes) if (note.id !== undefined && note.id !== null) byId.set(String(note.id), note);
    for (const [id, number] of numbers) {
      const note = byId.get(id);
      if (!note) continue;
      if (note.type !== undefined && note.type !== 'normal') continue;
      const prefix = `${this.root}${type}:${id}`;
      const story = new Story(this, type === 'footnote' ? 'FOOTNOTE' : 'ENDNOTE', prefix, holder.part);
      story.noteType = type;
      story.noteNumber = number;
      story.noteId = id;
      const blocks: TextBlock[] = [];
      this.blocks(note.content as Element[] | undefined, prefix, story, blocks);
      if (blocks.length === 0) continue;
      // the note is prefixed [n]: its own mark, or one added at its start
      const marked = blocks.some((b) => b.runs.some((r) => r.kind === 'NOTE_MARK'));
      if (!marked) {
        const first = blocks.find((b) => b.kind === 'PARAGRAPH');
        if (first) {
          const mark = new TextRun('NOTE_MARK', '', undefined);
          mark.noteType = type;
          mark.noteNumber = number;
          mark.noteId = id;
          first.runs.unshift(mark);
        }
      }
      // every block of the note says whose it is, a table's too
      for (const b of blocks) {
        if (b.noteType !== undefined) continue;
        b.noteType = type;
        b.noteNumber = number;
        b.noteId = id;
      }
      out.push(...blocks);
    }
  }

  // --- comments (REQ-504) ---------------------------------------------------------------------

  private comments(out: Map<string, TextComment>): void {
    this.storyRead(this.trees.main?.part.commentsPart);
    const part = this.trees.comments;
    if (!part) return;
    const extended = new Map<string, { done?: unknown; paraIdParent?: string }>();
    for (const ex of (this.trees.commentsExtended?.commentEx ?? []) as { paraId?: string; done?: unknown; paraIdParent?: string }[]) {
      if (ex.paraId) extended.set(ex.paraId.toUpperCase(), ex);
    }
    const idByParaId = new Map<string, string>();
    const anchored = this.trees.anchoredComments();
    for (const c of (part.tree.comment ?? []) as wml.Comments.Comment[]) {
      if (this.plan?.removesComment(c.id)) continue;
      const id = c.id === undefined || c.id === null ? '' : String(c.id);
      // a comment with no anchor in the document is none of its text: Word drops it on save (REQ-504)
      if (!anchored.has(id)) continue;
      const comment = new TextComment(id);
      comment.author = c.author;
      comment.initials = c.initials;
      const paraId = lastParaId(c.content as Element[] | undefined);
      // REQ-702's form: w:date's wall clock, the offset where the comments extensible part's w16cex:dateUtc gives it
      comment.date = revisionDateText(c.date, paraId === undefined ? undefined : this.trees.commentDatesUtc.get(paraId.toUpperCase()));
      const prefix = `${this.root}comment:${id}`;
      this.blocks(c.content as Element[] | undefined, prefix, new Story(this, 'COMMENT', prefix, part.part), comment.blocks);
      if (paraId !== undefined) {
        idByParaId.set(paraId.toUpperCase(), id);
        const ex = extended.get(paraId.toUpperCase());
        if (ex) {
          comment.resolved = ex.done === true || ex.done === 1 || ex.done === '1' || ex.done === 'true';
          comment.parentId = ex.paraIdParent;
        }
      }
      out.set(id, comment);
    }
    for (const comment of out.values()) {
      if (comment.parentId === undefined) continue;
      const parent = idByParaId.get(comment.parentId.toUpperCase());
      comment.parentId = parent;
      if (parent !== undefined) out.get(parent)?.replies.push(comment);
    }
  }

  // --- the view -------------------------------------------------------------------------------

  /** Whether the view removes a list member (always false in markup and on a resolved copy). */
  removes(item: unknown): boolean {
    if (this.passedOver.size > 0 && this.passedOver.has(unwrap(item))) return true;
    if (this.plan) return this.plan.removes(item);
    if (this.mode === 'planless' && this.view !== 'markup') {
      if (revisionHolder(item) === undefined) return false;
      return isInsertionName(nameOf(item)) !== (this.view === 'accepted');
    }
    return false;
  }

  /** Whether the view takes a content control away and leaves its content (an inserted one, rejected). */
  private unwraps(item: unknown): boolean {
    return this.plan !== undefined && this.plan.unwraps(item);
  }

  private joinsNext(p: wml.P): boolean {
    return this.plan !== undefined && this.plan.removesMark(p);
  }

  /**
   * The paragraph's properties in the view: its own (in the original view, those a tracked change of them recorded), or what
   * the plan gives a paragraph whose mark is gone with no paragraph next.
   */
  private viewPPr(p: wml.P): wml.PPr | undefined {
    if (this.plan) return this.plan.paragraphPropertiesOf(p);
    return this.planlessOriginal && p.pPr ? rejectedPPr(p.pPr, undefined) : p.pPr;
  }

  /** The run's formatting in the view: its own, or in the original view what a tracked change of it recorded (WD REQ-408). */
  private viewRPr(r: wml.R): wml.RPr | undefined {
    if (this.plan) return this.plan.runPropertiesOf(r);
    return this.planlessOriginal && r.rPr?.rPrChange ? rPrFromElements(r.rPr.rPrChange.rPr) : r.rPr;
  }

  /** The original view of content in no package, which has no plan to ask. */
  private get planlessOriginal(): boolean {
    return this.mode === 'planless' && this.view === 'original';
  }

  // --- hidden text (REQ-507) and formatting -----------------------------------------------------

  private isHiddenRun(r: wml.R, pPr: wml.PPr | undefined, cell: CellContext | undefined): boolean {
    const own = this.viewRPr(r);
    if (own?.vanish !== undefined) return on(own.vanish);
    return on(this.styleRPr(own?.rStyle?.val, pPr, cell)?.vanish);
  }

  /**
   * A run's formatting beyond its paragraph style's (CR-046 phase 3): bold, italic, struck through,
   * monospaced, each as the run's own property gives it, else its styles', where the paragraph style
   * alone doesn't give it. And, whatever the paragraph style says, what the text shows (docx4j CR-069;
   * CR-012 section 24): its case, folded the same way, a run under both caps and small caps being caps
   * (WD REQ-607); its vertical alignment (REQ-710); and a cased run's language. A run carrying only that.
   */
  private formatOf(r: wml.R, pPr: wml.PPr | undefined, cell: CellContext | undefined): TextRun {
    const own = this.viewRPr(r);
    const styles = this.styleRPr(own?.rStyle?.val, pPr, cell);
    const paragraph = this.styleRPr(undefined, pPr, cell);
    const f = new TextRun('TEXT', '', undefined);
    f.bold = onOf(own?.b, styles?.b) && !on(paragraph?.b);
    f.italic = onOf(own?.i, styles?.i) && !on(paragraph?.i);
    // struck once or twice (w:dstrike: docx4j CR-069 phase 4, CR-012 section 24.5), the paragraph style's either cancelling it
    f.struck = onOf(own?.strike, styles?.strike) || onOf(own?.dstrike, styles?.dstrike);
    f.strike = f.struck && !(on(paragraph?.strike) || on(paragraph?.dstrike));
    f.monospace = isMonospace(this.runFont(r, pPr, cell)) && !isMonospace(asciiFont(paragraph));
    f.caps = onOf(own?.caps, styles?.caps);
    f.smallCaps = !f.caps && onOf(own?.smallCaps, styles?.smallCaps);
    const vertAlign = own?.vertAlign ?? styles?.vertAlign;
    if (vertAlign?.val === 'superscript') f.verticalAlignment = 'SUPERSCRIPT';
    if (vertAlign?.val === 'subscript') f.verticalAlignment = 'SUBSCRIPT';
    if (f.caps || f.smallCaps) f.language = this.language(own, styles);
    return f;
  }

  /**
   * The language a cased run's capitals are mapped by (WD REQ-607): its own `w:lang/@w:val`, else its styles' (with the
   * document defaults'), else the `default_language` option, else the package's `defaultLanguage` (CR-042). `w:themeFontLang` is no link (WD 0.80, CR-012 section 24.8):
   * it chooses among the theme's fonts, and Word cases such a run by its editing language, which the option stands in for.
   */
  private language(own: wml.RPr | undefined, styles: wml.RPr | undefined): string {
    return langOf(own?.lang) ?? langOf(styles?.lang) ?? this.defaultLanguage;
  }

  /** What stands in where the document names no language, for this reading. */
  private get defaultLanguage(): string {
    return this.options.defaultLanguageFor(this.trees.pkg);
  }

  /** The run's font for `monospace`: its own `w:rFonts/@w:ascii`, else its styles'. */
  private runFont(r: wml.R, pPr: wml.PPr | undefined, cell: CellContext | undefined): string | undefined {
    const own = this.viewRPr(r);
    return asciiFont(own) ?? asciiFont(this.styleRPr(own?.rStyle?.val, pPr, cell));
  }

  /**
   * The effective run properties of the paragraph's style and a character style, in its table cell's context (the table
   * style and its conditional formats, CR-012 section 32) where it has one; cached by the styles' ids outside a table;
   * undefined without styles.
   */
  private styleRPr(rStyle: string | undefined, pPr: wml.PPr | undefined, cell: CellContext | undefined): wml.RPr | undefined {
    if (!this.resolver) return undefined;
    const pStyle = pPr?.pStyle?.val;
    const key = `${String(pStyle)}|${String(rStyle)}`;
    if (cell === undefined && this.styleRPrCache.has(key)) return this.styleRPrCache.get(key);
    let effective: wml.RPr | undefined;
    try {
      const styleOnly = rStyle === undefined ? undefined : { TYPE_NAME: 'org_docx4j_wml.RPr', rStyle: { TYPE_NAME: 'org_docx4j_wml.RStyle', val: rStyle } } as wml.RPr;
      const pPrStyle = pStyle === undefined ? undefined : { TYPE_NAME: 'org_docx4j_wml.PPr', pStyle: { TYPE_NAME: 'org_docx4j_wml.PPrBase.PStyle', val: pStyle } } as wml.PPr;
      effective = cell === undefined ? this.resolver.getEffectiveRPr(styleOnly, pPrStyle) : this.resolver.getEffectiveRPr(styleOnly, pPrStyle, cell);
    } catch {
      effective = undefined;
    }
    if (cell === undefined) this.styleRPrCache.set(key, effective); // in a cell, the cell's context decides too
    return effective;
  }

  private isHiddenMark(pPr: wml.PPr | undefined, cell: CellContext | undefined): boolean {
    const own = pPr?.rPr?.vanish;
    if (own !== undefined) return on(own);
    if (!this.resolver) return false;
    try {
      return on((cell === undefined ? this.resolver.getEffectiveParagraphMarkRPr(pPr) : this.resolver.getEffectiveParagraphMarkRPr(pPr, cell))?.vanish);
    } catch {
      return false;
    }
  }
}

// --- the anchored items ---------------------------------------------------------------------------

/** A text box: its content, read as a story of its own. */
class Box implements Anchored {
  constructor(private readonly content: wml.CTTxbxContent, readonly prefix: string) {}

  emit(x: Extractor, anchoring: Story, sink: TextBlock[]): void {
    const inner = new Story(x, 'TEXT_BOX', this.prefix, anchoring.part);
    inner.noteType = anchoring.noteType;
    inner.noteNumber = anchoring.noteNumber;
    inner.noteId = anchoring.noteId;
    x.blocks(this.content.content as Element[] | undefined, this.prefix, inner, sink);
  }
}

/** Legacy VML WordArt: a one-paragraph text box holding its `v:textpath/@string` (REQ-511). */
class WordArt implements Anchored {
  constructor(private readonly text: string, readonly prefix: string, private readonly shape: object) {}

  emit(x: Extractor, _anchoring: Story, sink: TextBlock[]): void {
    x.record(this.shape, `${this.prefix}/0`);
    sink.push(paragraphBlock('TEXT_BOX', `${this.prefix}/0`, this.text));
  }
}

/** SmartArt: its data part's text in reading order, a line a paragraph (REQ-511). */
class SmartArt implements Anchored {
  constructor(private readonly part: Part, readonly prefix: string) {}

  emit(x: Extractor, _anchoring: Story, sink: TextBlock[]): void {
    const model = x.trees.diagrams.get(this.part);
    if (model === undefined) {
      const anchor = this.prefix.slice(0, this.prefix.lastIndexOf('/'));
      x.warn(new TextWarning(TextWarning.CONTENT_NOT_READ, anchor, undefined, undefined, this.part.partName.name));
      return;
    }
    const starts = x.sources === undefined ? undefined : new Map<object, number>();
    const lines = smartArtLines(model, starts);
    for (const [point, i] of starts ?? []) x.record(point, `${this.prefix}/${i}`);
    lines.forEach((line, i) => sink.push(paragraphBlock('SMARTART', `${this.prefix}/${i}`, line)));
  }
}

// --- helpers ----------------------------------------------------------------------------------------

/** A nested reading's main story's blocks, given the story they are read into. */
function restory(blocks: readonly TextBlock[], story: TextStory): void {
  for (const b of blocks) {
    if (b.story === 'MAIN') b.story = story;
    for (const row of b.rows) for (const cell of row.cells) restory(cell.blocks, story);
  }
}

/** A paragraph block of one text run (docx4j `Embedded.paragraph`). */
function paragraphBlock(story: TextStory, address: string, text: string): TextBlock {
  const b = new TextBlock('PARAGRAPH', story, address);
  if (text !== '') b.runs.push(new TextRun('TEXT', text, undefined));
  return b;
}

/** A content control's content list, whatever its level. */
function sdtContentOf(v: unknown): Element[] | undefined {
  const content = (v as { sdtContent?: { content?: Element[] } } | undefined)?.sdtContent;
  return content?.content;
}

function textLength(block: TextBlock): number {
  let n = 0;
  for (const run of block.runs) if (run.kind === 'TEXT') n += run.text.length;
  return n;
}

function sameRevision(a: TextRevision | undefined, b: TextRevision | undefined): boolean {
  return a === undefined ? b === undefined : a.equals(b);
}

/** A `w:lang`'s `w:val`, trimmed; undefined for none or an empty one. */
function langOf(l: wml.CTLanguage | undefined): string | undefined {
  const v = l?.val?.trim();
  return v === undefined || v === '' ? undefined : v;
}

/** An on/off property: the run's own where it has one, else its styles'. */
function onOf(own: { val?: boolean } | undefined, styles: { val?: boolean } | undefined): boolean {
  if (own !== undefined) return on(own);
  return on(styles);
}

function twips(value: unknown): number | undefined {
  if (value === undefined || value === null) return undefined;
  const n = Number(value);
  return Number.isFinite(n) ? Math.trunc(n) : undefined;
}

function markRevisions(p: wml.P): number {
  const rPr = p.pPr?.rPr;
  if (!rPr) return 0;
  return (rPr.ins ? 1 : 0) + (rPr.del ? 1 : 0) + (rPr.moveFrom ? 1 : 0) + (rPr.moveTo ? 1 : 0);
}

/** The fonts whose characters are pictures, whatever their code points. */
const BULLET_FONTS: ReadonlySet<string> = new Set(['symbol', 'webdings', 'wingdings', 'wingdings 2', 'wingdings 3']);

/**
 * Whether a level's bullet is one only in its font, or a picture, and so written U+2022 (WD REQ-510): a private-use
 * character, a character of a symbol font, the `o` in Courier New of Word's second level, a `w:lvlPicBulletId`. One that is
 * ordinary text (a dash, a box) is written as it stands. The level is the instance's, its `w:lvlOverride` applied. docx4j
 * `isFontBullet`.
 */
function isFontBullet(label: string | undefined, level: NonNullable<NumberingResult['level']>): boolean {
  if (level.lvlPicBulletId !== undefined) return true;
  if (!level.isBullet || label === undefined || label === '') return false;
  if (/\p{Co}/u.test(label)) return true;
  const fonts = level.labelRPr?.rFonts;
  const font = (fonts?.ascii ?? fonts?.hAnsi)?.trim().toLowerCase();
  return font !== undefined && (BULLET_FONTS.has(font) || (label === 'o' && font === 'courier new'));
}

/** A paragraph's list label and what follows it (WD REQ-510); undefined for none, and for a level with no text and no picture. */
function listLabel(result: NumberingResult | undefined): string | undefined {
  if (!result || result.notNumbered) return undefined;
  let label = result.numString;
  if (label === undefined || label === '') label = result.bullet;
  if (result.level && isFontBullet(label, result.level)) label = '\u2022';
  if (label === undefined || label === '') return undefined;
  const suff = result.level?.suff;
  const suffix = suff === 'space' ? ' ' : suff === 'nothing' ? '' : '\t';
  return label + suffix;
}

/** What Word's update writes in a FORMTEXT with no default text: five en spaces (measured). */
const EMPTY_FORM_FIELD = '\u2002'.repeat(5);

/** The first run of a simple field's result, whose language its date is written in. */
function firstRun(items: readonly Element[] | undefined): wml.R | undefined {
  for (const item of items ?? []) {
    const v = unwrap(item);
    const found = typeOf(v) === R ? v as wml.R : firstRun(runItemsOfValue(v));
    if (found) return found;
  }
  return undefined;
}

function inCode(story: Story): boolean {
  return story.fields.some((f) => !f.separated);
}

/**
 * A story's field instructions in no field's code, as the document stores them, tracked or not: each end closes the last
 * field still open, and one open where the story ends has no code. docx4j `Extractor.codeInNoField`.
 */
function codeInNoField(items: readonly Element[]): ReadonlySet<object> {
  const met: { value: object; type: string | undefined; code: boolean }[] = [];
  const item = (o: unknown): boolean => {
    const v = unwrap(o) as object;
    if (typeOf(v) === AC) {
      visit(selectedBranchOf(v as mce.AlternateContent));
      return false;
    }
    const name = nameOf(o);
    if (name === 'instrText' || name === 'delInstrText') met.push({ value: v, type: undefined, code: true });
    else if (typeOf(v) === 'org_docx4j_wml.FldChar') met.push({ value: v, type: (v as wml.FldChar).fldCharType, code: false });
    return typeOf(v) !== 'org_docx4j_wml.CTTxbxContent';               // a story of its own
  };
  const visit = (list: readonly unknown[] | undefined): void => {
    for (const o of list ?? []) if (item(o)) walk(unwrap(o), 0, { item });
  };
  visit(items);

  const open: object[] = [];
  for (const { value, type } of met) {
    if (type === 'begin') open.push(value);
    else if (type === 'end') open.pop();
  }
  const unended = new Set(open);
  const text = new Set<object>();
  const fields: { code: boolean }[] = [];                              // those that have an end
  let codes = 0;
  for (const { value, type, code } of met) {
    if (code) {
      if (codes === 0) text.add(value);
    } else if (type === 'begin') {
      if (unended.has(value)) continue;
      fields.push({ code: true });
      codes++;
    } else {
      const f = fields[fields.length - 1];
      if (!f) continue;
      if (f.code) codes--;
      f.code = false;
      if (type === 'end') fields.pop();
    }
  }
  return text;
}

/**
 * Inside the cached result of a field whose result was computed (REQ-506), or a table of contents left out; for a field that
 * has just ended, whether it was in one: a simple field passed over hides none begun before it.
 */
function suppressed(story: Story, ended?: FieldState): boolean {
  return story.fields.some((f) => (f.computed !== undefined || f.toc) && !(ended && f.around?.has(ended)));
}

/** Inside a table of contents left out (D12). */
function inToc(story: Story): boolean {
  return story.fields.some((f) => f.toc);
}

/** A TOC field's instruction: a table of contents, of figures (`\c`), of anything it collects. */
export function isTocField(instr: string): boolean {
  const tokens = fieldTokens(instr);
  return tokens.length > 0 && tokens[0]!.toUpperCase() === 'TOC';
}

/** A SET field's code: Word stores its value as its result, under a bookmark of its name, and shows nothing (REQ-505). */
function isSetField(instr: string): boolean {
  const tokens = fieldTokens(instr);
  return tokens.length > 0 && tokens[0]!.toUpperCase() === 'SET';
}

/** A table of contents' code, shown under `field_codes` until it was known to be one, taken out again. */
function removeFieldCode(f: FieldState, para: ParagraphState): void {
  // what follows the field may merge with what preceded it, as it would with no field codes
  if (f.floorParagraph) f.floorParagraph.mergeFloor = f.previousFloor;
  if (f.codeBlock) {
    const runs = f.codeBlock.runs;
    for (let k = runs.length - 1; k >= Math.min(f.codeStart, runs.length); k--) if (runs[k]!.kind === 'FIELD_CODE') runs.splice(k, 1);
  }
  if (para.block !== f.codeBlock) {
    // a code over more than one paragraph: this one's code too
    const runs = para.block.runs;
    for (let k = runs.length - 1; k >= 0; k--) if (runs[k]!.kind === 'FIELD_CODE') runs.splice(k, 1);
  }
}

/** The link text being read is in: the `w:hyperlink`'s, else the innermost HYPERLINK field's whose result it is. */
function linkOf(para: ParagraphState): string | undefined {
  if (para.link !== undefined) return para.link;
  for (const f of para.story.fields) if (f.separated && f.link !== undefined) return f.link;
  return undefined;
}

/** The part a relationship of `host` names. */
function related(host: Part | undefined, rId: string | undefined): Part | undefined {
  if (!host || !rId) return undefined;
  const rels = host.getRelationshipsPart(false);
  if (!rels) return undefined;
  try {
    return rels.getPart(rId);
  } catch {
    return undefined;
  }
}

/** A `w:hyperlink`'s target: its relationship's target, and `#` and its anchor; else `#` and its anchor. */
function hyperlinkTarget(h: wml.P.Hyperlink, story: Story): string | undefined {
  let target: string | undefined;
  if (h.id && story.part) {
    const rel = story.part.getRelationshipsPart(false)?.getRelationshipById(h.id);
    if (rel?.target) target = rel.target;
  }
  const anchor = h.anchor === undefined || h.anchor === '' ? undefined : h.anchor;
  if (anchor !== undefined) return target === undefined ? `#${anchor}` : `${target}#${anchor}`;
  return target;
}

/**
 * A HYPERLINK field's target from its instruction (WD REQ-703): its address, and `#` and the bookmark its
 * `\l` names; undefined for any other field, or one with neither.
 */
export function fieldHyperlinkTarget(instr: string): string | undefined {
  const tokens = fieldTokens(instr);
  if (tokens.length === 0 || tokens[0]!.toUpperCase() !== 'HYPERLINK') return undefined;
  let address: string | undefined;
  let bookmark: string | undefined;
  for (let i = 1; i < tokens.length; i++) {
    const t = tokens[i]!;
    if (t.length === 2 && t[0] === '\\') {
      const sw = t[1]!.toLowerCase();
      // \l, \o, \t take an argument; \m and \n don't
      if ((sw === 'l' || sw === 'o' || sw === 't') && i + 1 < tokens.length) {
        const arg = tokens[++i]!;
        if (sw === 'l') bookmark = arg;
      }
    } else if (address === undefined) {
      address = t;
    }
  }
  if (address === '') address = undefined;
  if (bookmark === '') bookmark = undefined;
  if (bookmark !== undefined) return address === undefined ? `#${bookmark}` : `${address}#${bookmark}`;
  return address;
}

const isJavaWhitespace = (c: string): boolean => /[\t\n\x0B\f\r\x1C-\x1F \u1680\u2000-\u2006\u2008-\u200A\u2028\u2029\u205F\u3000]/.test(c);

/** A field instruction's words: a quoted argument is one, its quotes removed and `\\` and `\"` unescaped. */
function fieldTokens(instr: string | undefined): string[] {
  const tokens: string[] = [];
  if (!instr) return tokens;
  let i = 0;
  const n = instr.length;
  while (i < n) {
    const c = instr[i]!;
    if (isJavaWhitespace(c)) {
      i++;
    } else if (c === '"') {
      let out = '';
      i++;
      while (i < n && instr[i] !== '"') {
        let d = instr[i]!;
        if (d === '\\' && i + 1 < n && (instr[i + 1] === '\\' || instr[i + 1] === '"')) d = instr[++i]!;
        out += d;
        i++;
      }
      i++;                                                           // the closing quote
      tokens.push(out);
    } else {
      let j = i;
      while (j < n && !isJavaWhitespace(instr[j]!) && instr[j] !== '"') j++;
      tokens.push(instr.slice(i, j));
      i = j;
    }
  }
  return tokens;
}

function objectRun(para: ParagraphState, progId: string | undefined, state: RunState): void {
  const run = new TextRun('OBJECT', '', state.revision);
  run.progId = progId;
  para.block.runs.push(run);
}

/** A picture's non-visual properties. */
interface NonVisual { descr?: string; name?: string; title?: string; extLst?: { ext?: { uri?: string; any?: unknown }[] } }

/** `adec:decorative val="1"` among the properties' extensions. */
function decorative(nv: NonVisual | undefined): boolean {
  for (const ext of nv?.extLst?.ext ?? []) {
    if ((ext.uri ?? '').toUpperCase() !== DECORATIVE_EXT) continue;
    const any = ext.any;
    let val: unknown;
    if (typeof any === 'object' && any !== null && typeof (any as { getAttribute?: unknown }).getAttribute === 'function') {
      val = (any as globalThis.Element).getAttribute('val');
    } else {
      val = (unwrap(any) as { val?: unknown } | undefined)?.val;
    }
    if (val === true || val === 1 || val === '1' || String(val).toLowerCase() === 'true') return true;
  }
  return false;
}

function blipPart(pic: Obj, para: ParagraphState): Part | undefined {
  const blip = (pic.blipFill as { blip?: { embed?: string; extLst?: { ext?: { uri?: string; any?: unknown }[] } } } | undefined)?.blip;
  if (!blip) return undefined;
  // an SVG picture with no PNG copy: its svgBlip's (REQ-514, docx4j #699)
  return related(para.story.part, blip.embed) ?? related(para.story.part, svgBlipEmbed(blip));
}

/** An `a:blip`'s `asvg:svgBlip/@r:embed`. */
function svgBlipEmbed(blip: { extLst?: { ext?: { uri?: string; any?: unknown }[] } }): string | undefined {
  for (const ext of blip.extLst?.ext ?? []) {
    if ((ext.uri ?? '').toUpperCase() !== SVG_BLIP_EXTENSION) continue;
    const any = ext.any;
    if (typeof any === 'object' && any !== null && typeof (any as { getAttributeNS?: unknown }).getAttributeNS === 'function') {
      const id = (any as globalThis.Element).getAttributeNS(R_NS, 'embed');
      if (id) return id;
      continue;
    }
    const v = unwrap(any) as { embed?: string } | undefined;
    if (v?.embed) return v.embed;
  }
  return undefined;
}

/** A branch's text (`w:t`, `m:t`, `a:t`, a `w16se:symEx`'s character), normalised as REQ-1201 normalises. docx4j `normalized`. */
function branchText(branch: unknown[]): string {
  let out = '';
  const visitor: Visitor = {
    item: (item) => {
      const v = unwrap(item);
      const tn = typeOf(v);
      if (tn === 'org_docx4j_wml.Text' && nameOf(item) === 't') out += String((v as wml.Text).value ?? '');
      else if (tn === 'org_docx4j_math.CTText') out += String((v as { value?: string }).value ?? '');
      else if (tn === 'org_docx4j_dml.CTRegularTextRun') out += String((v as { t?: string }).t ?? '');
      else if (tn === 'org_docx4j_w15symex.CTSymEx') out += symExText(v as { _char?: string });
      return true;
    },
  };
  // each member as an item first: a run-level element's branch holds bare w:t
  for (const o of branch) if (visitor.item!(o) !== false) walk(unwrap(o), 0, visitor);
  return normalize(out);
}

/** The last paragraph's `w14:paraId` in a comment's content (a branch's too). */
function lastParaId(content: Element[] | undefined): string | undefined {
  let id: string | undefined;
  for (const o of content ?? []) {
    const v = unwrap(o);
    if (typeOf(v) === P && (v as wml.P).paraId) id = (v as wml.P).paraId;
    else if (typeOf(v) === AC) {
      const inner = lastParaId(selectedBranchOf(v as mce.AlternateContent));
      if (inner !== undefined) id = inner;
    }
  }
  return id;
}

function delimit(text: string, display: boolean): string {
  return display ? `$$${text}$$` : `$${text}$`;
}

/**
 * For a `w:ins` or `w:del` in an equation's run; one, or a `w:moveTo` or `w:moveFrom`, around its elements (docx4j
 * `5762e6b30`); or a structure's own (its `m:ctrlPr`'s `w:ins` or `w:del`, or the `w:del` inside that `w:ins`, Word's form for a
 * structure one author inserted and another deleted: docx4j `c8c09a13d`, round mathrev-w2, CR-041), whether it is an insertion
 * (a move's destination); else undefined.
 */
function mathRevisionType(o: unknown): boolean | undefined {
  const v = unwrap(o);
  const tn = typeOf(v);
  if (tn === 'org_docx4j_wml.RunIns') return true;
  if (tn === 'org_docx4j_wml.RunDel') return false;
  if (tn === 'org_docx4j_wml.RunTrackChange') {
    const name = nameOf(o);
    return name === 'moveTo' ? true : name === 'moveFrom' ? false : undefined;
  }
  if (tn === 'org_docx4j_wml.CTMathRunTrackChange') return nameOf(o) === 'ins';
  if (tn === 'org_docx4j_wml.CTRPrChange') {
    const parent = (v as { PARENT?: { TYPE_NAME?: string; ins?: unknown; del?: unknown; PARENT?: { TYPE_NAME?: string } } }).PARENT;
    if (parent?.TYPE_NAME === 'org_docx4j_math.CTCtrlPr') return parent.ins === v ? true : parent.del === v ? false : undefined;
    if (parent?.TYPE_NAME === 'org_docx4j_wml.CTRPrChange' && parent.del === v && parent.PARENT?.TYPE_NAME === 'org_docx4j_math.CTCtrlPr') return false;
  }
  return undefined;
}

/** The first deletion's and the first insertion's revision in an equation. */
function mathRevisions(v: unknown): [TextRevision | undefined, TextRevision | undefined] {
  const out: [TextRevision | undefined, TextRevision | undefined] = [undefined, undefined];
  walk(v, 0, {
    item: (item) => {
      const ins = mathRevisionType(item);
      if (ins !== undefined) {
        const tc = unwrap(item) as wml.CTTrackChange;
        const i = ins ? 1 : 0;
        out[i] ??= revisionOf(tc, ins ? 'INSERTION' : 'DELETION');
      }
      return true;
    },
  });
  return out;
}

/** An equation as LaTeX, what `keep` refuses left out; its runs' text where the converter doesn't have it (REQ-604). */
function latexOf(v: Obj, keep: (o: unknown) => boolean): string {
  const converter = new OmmlToLatex().keep(keep);
  try {
    return typeOf(v) === 'org_docx4j_math.CTOMathPara' ? converter.convertOMathPara(v as unknown as math.CTOMathPara)
      : converter.convertOMath(v as unknown as math.CTOMath);
  } catch {
    return mathRunsText(v, keep);
  }
}

/** An equation's runs' text (`m:t`, `w:t`), what `keep` refuses left out: REQ-604's text for an equation not converted. */
function mathRunsText(v: unknown, keep: (o: unknown) => boolean): string {
  let out = '';
  const item = (o: unknown): void => {
    const ov = unwrap(o);
    const tn = typeOf(ov);
    if (tn === 'org_docx4j_math.CTText') out += String((ov as { value?: string }).value ?? '');
    else if (tn === 'org_docx4j_wml.Text' && nameOf(o) === 't') out += String((ov as wml.Text).value ?? '');
  };
  const visit = (value: unknown, depth: number): void => {
    if (value === undefined || value === null || depth > 64) return;
    const tn = typeOf(value);
    if (tn === 'org_docx4j_math.CTR') {
      // a wrapper's content, the view's rule applied to what is nested in it too (m:r/w:ins/w:del: docx4j
      // mathRunItems, 28b5a4e91, CR-041)
      const items = (list: unknown[]): void => {
        for (const o of list) {
          if (!keep(o)) continue;
          const ov = unwrap(o);
          if (typeOf(ov) === 'org_docx4j_wml.CTMathRunTrackChange') items((ov as { rest?: unknown[] }).rest ?? []);
          else item(o);
        }
      };
      items((value as { content?: unknown[] }).content ?? []);
      return;
    }
    if (tn === 'org_docx4j_math.CTCtrlPr') return;
    for (const child of children(value)) {
      if (!keep(child)) continue;
      visit(unwrap(child), depth + 1);
    }
  };
  visit(v, 0);
  return out;
}

