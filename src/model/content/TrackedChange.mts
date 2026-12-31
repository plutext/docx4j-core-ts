// A subset of Office JS `Word.TrackedChange` over Word's revision markup (ECMA-376 17.13.5).
// Accepting and rejecting follow docx4j's AcceptTrackedChanges (docx4j-core
// org.docx4j.convert.out.common.preprocess): a w:ins is unwrapped, a w:del removed, a deleted
// paragraph mark joins its paragraph with the next. CR-002 phase F.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type * as math from '@docx4j/generated-objects-ts/modules/org_docx4j_math';
import type * as mce from '@docx4j/generated-objects-ts/modules/org_docx4j_mce';
import { textOf } from '@docx4j/generated-objects-ts/builders/wml';
import { Docx4JException } from '../../opc/exceptions.mjs';
import { type Element, type Located, type RevisionKind, typeNameOf, runItemsOf, revisionKindOf, linkParents, segmentsOf, textOfView, cellsOf, rowsOf, childrenOf, W_NS, itemTextOf, selectedBranchOf, branchesOf, BRANCH_TYPES, ALTERNATE_CONTENT } from './tree.mjs';
import { removeMarkers } from './comments.mjs';
import { Range } from './Range.mjs';
import { storyLayout, storyOf as storyOfParagraph } from './story.mjs';
import type { Paragraph } from './Paragraph.mjs';
import type { Body } from './Body.mjs';
import { rPrFromElements } from '@docx4j/generated-objects-ts/builders/wml';
import { revisionDateOf, toRestoredText, toDeletedText, restoreRPr, restorePPr, restoredPPr, pruneParagraphProperties, HOLDER_TYPES, holderItemsOf } from './tracking.mjs';
import { type PartlyDeletedField, type PartlyDeletedFields, holdsFieldEnds, isRangeMarker, partlyDeletedFieldsIn } from './partlyDeletedFields.mjs';
import { tableRecordsOf, hasTableRecords, tableChangeText, rowText as tableRowText, acceptTable, rejectTable } from './tableRevisions.mjs';
import { deepCopy } from '@docx4j/generated-objects-ts';
import type { Part } from '../../parts/Part.mjs';
import type { XmlPart } from '../../parts/XmlPart.mjs';
import { relationshipIdsIn, dropRelationshipsUnused, queueRelationshipRemovals, type RelationshipRemovals } from './relationships.mjs';

/** Office JS `Word.ChangeTrackingState` (`Unknown` is not produced here). */
export type TrackedChangeType = 'Added' | 'Deleted' | 'Formatted' | 'None' | 'Unknown';

/**
 * docx4j's finer kind of change (its `TrackedChange.Kind`, CR-043), the names verbatim, as data values
 * a filter written for docx4j or passed as JSON carries over in (CR-011 D3). `INSERTION`, `DELETION` and
 * `FORMATTING` are a group's whose pieces are of more than one kind.
 */
export type TrackedChangeKind =
  | 'RUN_INSERTION' | 'RUN_DELETION' | 'MOVE'
  | 'PARAGRAPH_MARK_INSERTION' | 'PARAGRAPH_MARK_DELETION'
  | 'RUN_PROPERTIES' | 'PARAGRAPH_MARK_PROPERTIES' | 'PARAGRAPH_PROPERTIES'
  | 'ROW_INSERTION' | 'ROW_DELETION'
  | 'FIELD_INSERTION' | 'CONTENT_CONTROL_INSERTION' | 'CONTENT_CONTROL_DELETION'
  | 'MATH_STRUCTURE_INSERTION' | 'MATH_STRUCTURE_DELETION'
  | 'INSERTION' | 'DELETION' | 'FORMATTING'
  | 'TABLE_PROPERTIES' | 'SECTION_PROPERTIES'
  | 'CELL_INSERTION' | 'CELL_DELETION';

/** Which piece of revision markup a `TrackedChange` is over (an extension: Office JS has no such member). */
export type TrackedChangeTarget =
  /** `w:ins` / `w:del` / `w:moveFrom` / `w:moveTo` around runs. */
  | { kind: 'run'; revision: RevisionKind; element: Element; owner: Element[]; value: wml.CTTrackChange }
  /** `w:pPr/w:rPr/w:ins` or `w:pPr/w:rPr/w:del`: the paragraph mark. */
  | { kind: 'mark'; mark: 'ins' | 'del'; value: wml.CTTrackChange }
  /** `w:rPr/w:rPrChange`: a run's formatting. */
  | { kind: 'runProperties'; run: wml.R; value: wml.CTRPrChange }
  /** `w:pPr/w:pPrChange`: the paragraph's properties. */
  | { kind: 'paragraphProperties'; value: wml.CTPPrChange }
  /**
   * `w:trPr/w:ins` or `w:trPr/w:del`: a table row. `inner` is the revision markup the row's own
   * cells carry (the `w:ins` or `w:del` around their runs and on their paragraph marks), which
   * `Body.getTrackedChanges` reports through the row rather than separately, as Office JS does:
   * one change per row. Accepting or rejecting the row applies them too. `table` is the table the
   * row is in, which goes with its last row.
   */
  | { kind: 'row'; row: 'ins' | 'del'; tr: Element<wml.Tr>; owner: Element[]; value: wml.CTTrackChange; inner: TrackedChange[]; table?: Located<wml.Tbl> }
  /**
   * Touching insertions, deletions or formatting changes by one author - `w:ins` or `w:del` around
   * runs and inserted or deleted paragraph marks, or runs' `w:rPrChange`, with nothing unrevised
   * between them - which Office JS lists as one change (CR-002 section 29, checks 22, 23 and 28): a
   * deleted paragraph's text and mark, a deletion across a mark, bold put on two runs of different
   * formatting. `pieces` are the single changes, in document order; `value` is the first's.
   */
  | { kind: 'group'; revision: 'ins' | 'del' | 'format'; pieces: TrackedChange[]; value: wml.CTTrackChange }
  /**
   * A table's property records - `w:tblPrChange`, `w:tblGridChange`, `w:tblPrExChange`, and every
   * `w:trPrChange` and `w:tcPrChange` in it - which Word writes as one set for one change and Office
   * JS lists as one `Formatted` change (CR-002 section 35, checks 27 and 28). `value` is the table's
   * record, else the first row's or cell's.
   */
  | { kind: 'tableProperties'; tbl: Element<wml.Tbl>; value: wml.CTTrackChange }
  /** `w:tcPr/w:cellIns` or `w:tcPr/w:cellDel`: an inserted or deleted cell (section 35, check 27). */
  | { kind: 'cell'; cell: 'ins' | 'del'; tc: Element<wml.Tc>; owner: Element[]; tr: wml.Tr; value: wml.CTTrackChange }
  /** `w:pPr/w:rPr/w:rPrChange`: a paragraph mark's formatting, which groups with its runs' (check 27). */
  | { kind: 'markProperties'; value: wml.ParaRPrChange }
  /**
   * `w:sectPr/w:sectPrChange`: a section's properties, at a paragraph's section break or the body's
   * last section. `text` is the section's, as Office JS reports it (check 27: the text, then `\f`).
   */
  | { kind: 'sectionProperties'; sectPr: wml.SectPr; value: wml.CTSectPrChange; text: string }
  /**
   * A content control or custom XML element that is itself an insertion: `w:customXmlInsRangeStart`
   * and `w:customXmlInsRangeEnd` around it, the end first inside its content, and a second pair the
   * other way round at its end - Word's form for a control put in under tracking (check 30, CR-002
   * section 37 item 7), which groups with the insertions around and inside it. `holder` is the
   * `w:sdt` or `w:customXml`, `owner` the list holding it, `outer` the pair in that list and `inner`
   * the pair in its content. Rejecting takes the element away and leaves its content where it
   * stood; accepting takes the markers away. Its text is its content's, which the pieces inside
   * report. Or a deletion, `revision` `del`: the same form with `w:customXmlDelRangeStart` and `End`,
   * Word's for a control a tracked deletion took (check 54 cases 15 and 17; CR-014 section 12), which
   * groups with the deletions around and inside it; accepting takes the element away, rejecting the markers.
   */
  | { kind: 'holder'; revision: 'ins' | 'del'; holder: Element; owner: Element[]; outer: [Element, Element]; inner: [Element, Element]; value: wml.CTTrackChange }
  /**
   * A field Word inserted under tracking, in its own form: a `w:ins` around the field's begin and
   * instruction runs and another around its end, the separator and the result between them plain
   * (check 30, `field-inserted`). Office JS lists it as one `Added` change whose text is the result's,
   * and Word's Reject All took the whole field away, the result with it (CR-002 section 44). `span` is
   * the items of `owner` from the first `w:ins` to the last.
   */
  | { kind: 'field'; span: Element[]; owner: Element[]; value: wml.CTTrackChange }
  /**
   * A `w:ins` or `w:del` inside an `m:r`, which is where Word writes an equation's text inserted or
   * deleted (`m:r` > `w:ins` > `m:rPr`, `w:rPr`, `m:t`; docx4j's `tracked-changes-equations.docx`).
   * `item` is the `w:ins` or `w:del` in the run's content, `run` the `m:r` and `runOwner` its list.
   * Kept, its content takes its place in the run; not kept, it goes, and a run left with no text with it
   * (CR-002 section 51). `equation` is the `m:oMath` or `m:oMathPara` in the paragraph that holds it.
   * `holder` is the list `item` was listed in: the run's content, or the `rest` of the `w:ins` or `w:del` around it,
   * Word's `m:r/w:ins/w:del` for inserted math another author deleted (docx4j `28b5a4e91`, round mathrev-w1, CR-041).
   */
  | { kind: 'mathRun'; revision: 'ins' | 'del'; item: Element; run: Element<math.CTR>; runOwner: Element[]; holder: Element[]; value: wml.CTMathRunTrackChange; equation?: Element }
  /**
   * A `w:ins` or `w:del` in an equation structure's `m:ctrlPr`, Word's mark of an `m:sSup`, an `m:acc`,
   * ... inserted or deleted as a whole. `structure` is that element and `owner` its list, two up from
   * the `m:ctrlPr`; undefined for an argument's own `m:ctrlPr` (an `m:e`'s), which marks no structure.
   * Kept, the marker goes and the run properties it recorded become the control's; not kept, the
   * structure goes whole, as Word's Accept All and Reject All did (CR-002 section 51). `nestedIn` is the
   * `m:ctrlPr`'s `w:ins` for the `w:del` inside it, Word's form for a structure one author inserted and another
   * deleted (docx4j `c8c09a13d`, round mathrev-w2, CR-041); undefined for the `m:ctrlPr`'s own.
   */
  | { kind: 'mathStructure'; revision: 'ins' | 'del'; ctrlPr: math.CTCtrlPr; structure?: Element; owner?: Element[]; value: wml.CTRPrChange; nestedIn?: wml.CTRPrChange; equation?: Element };

/**
 * A subset of Office JS `Word.TrackedChange`: `type`, `author`, `date`, `text`, `accept()`,
 * `reject()` and `getRange()`, plus `element`, `id`, `target`, and docx4j's `kind`, `part` and
 * `pieces` (CR-011) as extensions. A view, like `Paragraph` and `Range`: it holds the markup it is
 * over, nothing is cached.
 */
export class TrackedChange {
  constructor(
    readonly target: TrackedChangeTarget,
    /** The paragraph the change is in; undefined for a row revision. */
    readonly paragraph: Paragraph | undefined,
    /** The body a change without a paragraph (a row, a cell) is in, for the notes it may take away. */
    readonly body?: Body,
  ) {}

  /** Office JS `Word.ChangeTrackingState`. */
  get type(): TrackedChangeType {
    const t = this.target;
    switch (t.kind) {
      case 'run': return t.revision === 'ins' || t.revision === 'moveTo' ? 'Added' : 'Deleted';
      case 'mark': return t.mark === 'ins' ? 'Added' : 'Deleted';
      case 'row': return t.row === 'ins' ? 'Added' : 'Deleted';
      case 'group': return t.revision === 'ins' ? 'Added' : t.revision === 'del' ? 'Deleted' : 'Formatted';
      case 'cell': return t.cell === 'ins' ? 'Added' : 'Deleted';
      case 'holder': return t.revision === 'ins' ? 'Added' : 'Deleted';
      case 'field': return 'Added';
      case 'mathRun': case 'mathStructure': return t.revision === 'ins' ? 'Added' : 'Deleted';
      default: return 'Formatted';
    }
  }

  get author(): string {
    return this.target.value.author;
  }

  /**
   * When the change was made: `w16du:dateUtc` if the markup has it, else `w:date` read as Word writes
   * it, local wall-clock time in the package's `dateTimeZone`, else the runtime's (`revisionDateOf`,
   * CR-002 section 29, CR-018); a group's is its first piece's, as Office JS reports it.
   */
  get date(): Date | undefined {
    return revisionDateOf(this.target.value, (this.package_ as { dateTimeZone?: string } | undefined)?.dateTimeZone);
  }

  /** The annotation id (`w:id`; an extension). */
  get id(): number {
    return this.target.value.id;
  }

  /**
   * docx4j's kind of change (an extension; its `TrackedChange.getKind()`, CR-011): `target.kind` in
   * docx4j's names, an equation's runs as runs. A group's is its pieces' when they are all of one kind,
   * else `INSERTION`, `DELETION` or `FORMATTING`.
   */
  get kind(): TrackedChangeKind {
    const t = this.target;
    switch (t.kind) {
      case 'run': return t.revision === 'ins' ? 'RUN_INSERTION' : t.revision === 'del' ? 'RUN_DELETION' : 'MOVE';
      case 'mark': return t.mark === 'ins' ? 'PARAGRAPH_MARK_INSERTION' : 'PARAGRAPH_MARK_DELETION';
      case 'runProperties': return 'RUN_PROPERTIES';
      case 'markProperties': return 'PARAGRAPH_MARK_PROPERTIES';
      case 'paragraphProperties': return 'PARAGRAPH_PROPERTIES';
      case 'row': return t.row === 'ins' ? 'ROW_INSERTION' : 'ROW_DELETION';
      case 'field': return 'FIELD_INSERTION';
      case 'holder': return t.revision === 'ins' ? 'CONTENT_CONTROL_INSERTION' : 'CONTENT_CONTROL_DELETION';
      case 'mathRun': return t.revision === 'ins' ? 'RUN_INSERTION' : 'RUN_DELETION';
      case 'mathStructure': return t.revision === 'ins' ? 'MATH_STRUCTURE_INSERTION' : 'MATH_STRUCTURE_DELETION';
      case 'tableProperties': return 'TABLE_PROPERTIES';
      case 'sectionProperties': return 'SECTION_PROPERTIES';
      case 'cell': return t.cell === 'ins' ? 'CELL_INSERTION' : 'CELL_DELETION';
      case 'group': {
        const first = t.pieces[0]!.kind;
        if (t.pieces.every((piece) => piece.kind === first)) return first;
        return t.revision === 'ins' ? 'INSERTION' : t.revision === 'del' ? 'DELETION' : 'FORMATTING';
      }
    }
  }

  /**
   * The part the change's story is in (an extension; docx4j's `getPart()`, CR-011): the main document
   * part, a header or footer part, the footnotes, endnotes or comments part. A text box's change gives
   * the part the text box is in.
   */
  get part(): XmlPart<unknown> | undefined {
    return this.body_?.part;
  }

  /**
   * The single changes this one groups, in document order (an extension; docx4j's `getPieces()`,
   * CR-011); a change that is no group is its own one piece. A filter's conditions are met or not by
   * each piece, and each can be accepted or rejected on its own.
   */
  get pieces(): readonly TrackedChange[] {
    return this.target.kind === 'group' ? this.target.pieces : [this];
  }

  /** The markup this change is over (an extension): the `w:ins` element, the `w:rPrChange`, ... */
  get element(): object {
    const t = this.target;
    switch (t.kind) {
      case 'run': return t.element;
      case 'row': return t.tr;
      case 'group': return t.pieces[0]!.element;
      case 'tableProperties': return t.tbl;
      case 'cell': return t.tc;
      case 'sectionProperties': return t.sectPr;
      case 'holder': return t.holder;
      case 'field': return t.span[0]!;
      case 'mathRun': return t.item;
      case 'mathStructure': return t.structure ?? t.ctrlPr;
      default: return t.value;
    }
  }

  /** The text the change covers; `\r` for a paragraph mark, as Office JS gives it (check 22). */
  get text(): string {
    const t = this.target;
    switch (t.kind) {
      case 'mark': return '\r';
      case 'markProperties': return '\r';
      case 'group': return t.pieces.map((piece) => piece.text).join('');
      case 'tableProperties': return tableChangeText(t.tbl.value);
      case 'cell': return tableRowText(t.tr);
      case 'sectionProperties': return t.text;
      case 'run': return segmentsOf(t.element.value as object, { view: t.revision === 'ins' || t.revision === 'moveTo' ? 'accepted' : 'original', characters: 'textOf' }).map((s) => s.text).join('');
      case 'runProperties': return textOf(t.run);
      // the field's result: its instruction is no text, as Office JS reports it (check 30: "1")
      case 'field': return segmentsOf({ content: t.span }, { view: 'accepted', characters: 'textOf' }).map((s) => s.text).join('');
      case 'paragraphProperties': return this.paragraph?.text ?? '';
      // a deleted row's content is `w:delText` inside `w:del`, which the accepted view skips:
      // its text is what the row said before, as for a run deletion
      case 'row': return rowText(t.tr.value, t.row === 'del' ? 'original' : 'accepted');
      // an equation's text: its m:t, as docx4j gives it, an insertion's as accepted and a deletion's as rejected, so a
      // deletion nested in an insertion is the deletion's text (CR-041); a structure's own marker covers no text
      case 'mathRun': return mathRunText((t.value.rest ?? []) as Element[], t.revision === 'ins' ? 'accepted' : 'original');
      default: return '';
    }
  }

  /** The range the change covers; a deletion is a collapsed range where it sits in the accepted text. */
  getRange(): Range | undefined {
    const p = this.paragraph;
    if (!p) return undefined;
    const t = this.target;
    if (t.kind === 'run') {
      const [start, end] = spanOf(p, t.element);
      return new Range(p, start, end);
    }
    if (t.kind === 'group') {
      // the group from where its first piece starts to where its last ends, across paragraphs where its pieces are
      // in several (CR-014 phase 1; check 52: an insertion through a paragraph's mark is one change whose range
      // spans both paragraphs). A mark ends its own paragraph's range (check 53: an inserted paragraph's range is
      // that paragraph, its mark included). A deletion is collapsed where it starts, its text no longer in the
      // accepted view, as Word's default view reads it (check 53). Until then a group's range was its part in the
      // paragraph it starts in.
      const ranges = t.pieces.filter((piece) => piece.target.kind === 'run' || piece.target.kind === 'runProperties' || piece.target.kind === 'field')
        .map((piece) => piece.getRange()).filter((r): r is Range => r !== undefined);
      const marks = t.pieces.filter((piece) => piece.target.kind === 'mark' && piece.paragraph !== undefined).map((piece) => piece.paragraph!);
      if (ranges.length === 0 && marks.length === 0) return t.pieces[0]!.getRange();
      // within one paragraph, as most groups are: no story to lay out
      if (marks.length === 0 && ranges.every((r) => r.paragraph.element === ranges[0]!.paragraph.element && !r.spansParagraphs)) {
        return new Range(ranges[0]!.paragraph, Math.min(...ranges.map((r) => r.start)), Math.max(...ranges.map((r) => r.end)));
      }
      const layout = storyLayout(storyOfParagraph(p.p).items, (element, container) => p.viewOf(element, container).text);
      const at = (paragraph: Paragraph, offset: number): number => {
        const i = layout.indexOf(paragraph.p);
        return i < 0 ? Number.NaN : layout.paragraphs[i]!.start + offset;
      };
      // each piece's span in the story's text; a mark's is its paragraph's end, holding the mark
      const spans: { start: number; end: number; mark?: Paragraph }[] = ranges.map((r) => ({ start: at(r.paragraph, r.start), end: at(r.endParagraph, r.end) }));
      for (const paragraph of marks) spans.push({ start: at(paragraph, paragraph.text.length), end: at(paragraph, paragraph.text.length), mark: paragraph });
      if (spans.some((span) => Number.isNaN(span.start) || Number.isNaN(span.end))) {
        const here = ranges.filter((r) => r.paragraph.element === p.element);
        return here.length === 0 ? ranges[0] ?? t.pieces[0]!.getRange()
          : new Range(p, Math.min(...here.map((r) => r.start)), Math.max(...here.map((r) => r.end)));
      }
      const from = Math.min(...spans.map((span) => span.start));
      const first = layout.paragraphs.find((sp) => sp.start <= from && from <= sp.end)!;
      const view = (sp: typeof first): Paragraph => (sp.element === p.element ? p : p.viewOf(sp.element, sp.container));
      if (this.type === 'Deleted') return new Range(view(first), from - first.start, from - first.start);
      // the last end, a mark's after text ending at the same place
      const last = spans.reduce((a, b) => (b.end > a.end || (b.end === a.end && b.mark !== undefined) ? b : a));
      const lastParagraph = layout.paragraphs.find((sp) => sp.start <= last.end && last.end <= sp.end && (last.mark === undefined || sp.element === last.mark.element))!;
      return new Range(view(first), from - first.start, last.end - lastParagraph.start, false, last.mark !== undefined,
        lastParagraph === first ? undefined : view(lastParagraph));
    }
    if (t.kind === 'mark') {
      // a paragraph's mark alone: inserted, the mark (check 53: \r); deleted, collapsed at the paragraph's end,
      // as Word's default view reads it. Until CR-014 phase 1 it was the paragraph's whole range
      const length = p.text.length;
      return new Range(p, length, length, false, t.mark === 'ins');
    }
    if (t.kind === 'field') {
      const [start] = spanOf(p, t.span[0]!);
      const length = segmentsOf({ content: t.span }, { hidden: p.hiddenRuns() }).map((s) => s.text).join('').length;
      return new Range(p, start, start + length);
    }
    if (t.kind === 'runProperties') {
      const segs = p.segments().filter((s) => s.run === t.run);
      if (segs.length === 0) return p.getRange('Start');
      return new Range(p, segs[0]!.start, segs[segs.length - 1]!.end);
    }
    // the equation's text, Word's drawing of it, since CR-012 phase 4; collapsed where it stands when the
    // view leaves it none
    if ((t.kind === 'mathRun' || t.kind === 'mathStructure') && t.equation) {
      const equation = p.segments().find((seg) => seg.math && seg.item === t.equation);
      if (equation) return new Range(p, equation.start, equation.end);
      const [at] = spanOf(p, t.equation);
      return new Range(p, at, at);
    }
    return p.getRange('Whole');
  }

  /**
   * Keeps the change: a `w:ins` is unwrapped, a `w:del` removed, a deleted mark joins the paragraphs.
   * Either half of a move keeps the whole move, as Word's Review tab does (CR-002 section 29).
   *
   * Returns whether it acted: false, changing nothing, when the change has been resolved since it was
   * listed (CR-002 section 53). An extension: Office JS's `accept()` returns nothing.
   */
  accept(): boolean {
    if (!this.isCurrent()) return false;
    resolving(this.package_, this.body_, () => {
      if (resolution && !resolution.fields) acceptFieldsOverParagraphs([this]);   // resolve-all has done so for the pass
      this.acceptHere();
      this.resolveTwins('accept');
    });
    return true;
  }

  /**
   * The change's twins resolved the same way: the changes in the other branches of the kept
   * `mc:AlternateContent` this one was listed from, paired with it by kind and position (`pairTwins`,
   * docx4j's; CR-013 phase 3), each with its own twins. A group's twins are its pieces', which its
   * pieces resolve. A twin resolved since it was listed is passed over.
   */
  private resolveTwins(what: 'accept' | 'reject'): void {
    for (const twin of twinsOf.get(this) ?? []) if (twin.isCurrent()) twin[what]();
  }

  private acceptHere(): void {
    const t = this.target;
    switch (t.kind) {
      case 'run':
        if ((t.revision === 'moveFrom' || t.revision === 'moveTo') && (resolveMove(this, 'accept') || resolveRangelessHalf(this, 'accept'))) return;
        if (t.revision === 'ins' || t.revision === 'moveTo') { unwrap(t); return; }
        // a field with its begin or its end in the deletion goes whole, as in Word (CR-002 section 79)
        if (t.revision === 'del') for (const field of fieldsGoingWith(t.element, this.paragraph)) removeFieldWith(field, t.element);
        removeRevision(t, this.paragraph);
        return;
      case 'mark':
        if (t.mark === 'ins') dropMark(this.markParagraph(), 'ins'); else joinWithNext(this.markParagraph() ?? this.requireParagraph());
        return;
      case 'runProperties':
        delete t.run.rPr?.rPrChange;
        return;
      case 'paragraphProperties': {
        const p = this.requireParagraph().p;
        delete p.pPr?.pPrChange;
        pruneParagraphProperties(p);
        return;
      }
      case 'row':
        // an accepted insertion keeps the row, so its content's own w:ins must go with the
        // w:trPr/w:ins; an accepted deletion takes the row and everything in it away
        if (t.row === 'ins') { delete t.tr.value.trPr?.ins; pruneRowProperties(t.tr.value); applyInner(t.inner, 'accept'); }
        else removeRow(t);
        return;
      case 'group':
        resolvePieces(t.pieces, 'accept');
        return;
      case 'tableProperties':
        acceptTable(t.tbl.value);
        return;
      case 'cell':
        // an inserted cell stays, a deleted one goes (check 27)
        if (t.cell === 'ins') delete t.tc.value.tcPr?.cellIns; else removeCell(t.tc, t.owner, t.tr);
        return;
      case 'markProperties': {
        const p = this.requireParagraph().p;
        delete p.pPr?.rPr?.rPrChange;
        pruneParagraphProperties(p);
        return;
      }
      case 'sectionProperties':
        delete t.sectPr.sectPrChange;
        return;
      case 'holder':
        // an insertion: the element stays, the markers go (check 30: accept all leaves the control, no marker);
        // a deletion: the element goes, its content with it (check 54 case 15: Word's Accept All took the control)
        if (t.revision === 'ins') removeHolderMarkers(t);
        else removeHolder(t);
        return;
      case 'field':
        for (const el of t.span) {
          if (revisionKindOf(el) === 'ins') unwrap({ kind: 'run', revision: 'ins', element: el, owner: currentOwner(t.owner, el), value: el.value as wml.CTTrackChange });
        }
        return;
      case 'mathRun':
        resolveMathRun(t, t.revision === 'ins');
        return;
      case 'mathStructure':
        resolveMathStructure(t, t.revision === 'ins');
        return;
    }
  }

  /**
   * Puts back what was there: a `w:ins` is removed, a `w:del` restored, a `w:rPrChange` re-applied.
   * Either half of a move rejects the whole move, as Word's Review tab does (CR-002 section 29).
   *
   * Returns whether it acted, as `accept()` does.
   */
  reject(): boolean {
    if (!this.isCurrent()) return false;
    resolving(this.package_, this.body_, () => { this.rejectHere(); this.resolveTwins('reject'); });
    return true;
  }

  /**
   * Whether the record this view was listed for, `target.value`, is still where it was listed. A view
   * whose change has been resolved since, by itself or by another verb, does nothing; otherwise it
   * would act on what stands there now (CR-002 section 53). The record is compared by identity. docx4j's
   * views throw instead, once any change on the package has been resolved since they were listed; that
   * would stop a loop resolving one listing last first, as `Body.acceptAll` does.
   */
  private isCurrent(): boolean {
    const t = this.target;
    const inList = (owner: Element[], element: Element): boolean => currentOwner(owner, element).includes(element);
    switch (t.kind) {
      case 'run':
        return inList(t.owner, t.element);
      case 'mathRun':
        // in the list it was listed in, or the one that took it, and its m:r still in the equation: a deletion nested
        // in an insertion rejected since went with the insertion's run (CR-041)
        return mathOwner(t.holder, t.item).includes(t.item) && inList(t.runOwner, t.run as Element);
      case 'tableProperties':
        return hasTableRecords(t.tbl.value);                 // resolved from the table's records as they stand
      case 'group':
        return t.pieces.some((piece) => piece.isCurrent());  // each piece decides for itself
      case 'mark':
        return this.markParagraph() !== undefined;
      case 'runProperties':
        return t.run.rPr?.rPrChange === t.value;
      case 'paragraphProperties':
        return this.paragraph?.p.pPr?.pPrChange === t.value;
      case 'markProperties':
        return this.paragraph?.p.pPr?.rPr?.rPrChange === t.value;
      case 'sectionProperties':
        return t.sectPr.sectPrChange === t.value;
      case 'row':
        return t.tr.value.trPr?.[t.row] === t.value && inList(t.owner, t.tr as Element);
      case 'cell':
        return t.tc.value.tcPr?.[t.cell === 'ins' ? 'cellIns' : 'cellDel'] === t.value && inList(t.owner, t.tc as Element);
      case 'holder':
        return inList(t.owner, t.outer[0]);
      case 'field':
        return t.span.length > 0 && inList(t.owner, t.span[0]!);
      case 'mathStructure':
        // an equation's lists are not the ones childrenOf gives its PARENT, so the structure's own; a nested
        // deletion is current while it is in the m:ctrlPr's w:ins it was listed in
        return (t.nestedIn ? t.ctrlPr.ins === t.nestedIn && t.nestedIn.del === t.value : t.ctrlPr[t.revision] === t.value)
          && (!t.structure || !t.owner || currentOwner(t.owner, t.structure).includes(t.structure));
    }
  }

  private rejectHere(): void {
    const t = this.target;
    switch (t.kind) {
      case 'run':
        if ((t.revision === 'moveFrom' || t.revision === 'moveTo') && (resolveMove(this, 'reject') || resolveRangelessHalf(this, 'reject'))) return;
        if (t.revision === 'ins' || t.revision === 'moveTo') removeRevision(t, this.paragraph); else restoreDeleted(t);
        return;
      case 'mark':
        if (t.mark === 'del') dropMark(this.markParagraph(), 'del');
        else {
          const paragraph = this.markParagraph() ?? this.requireParagraph();
          if (!joinWithNext(paragraph) && resolution) (resolution.ends ??= new Set()).add(paragraph.p);
        }
        return;
      case 'runProperties':
        restoreRPr(t.run, rPrFromElements(t.value.rPr));
        return;
      case 'paragraphProperties': {
        const paragraph = this.requireParagraph();
        restorePPr(paragraph.p, t.value.pPr);
        const pPr = paragraph.p.pPr;
        if (!pPr) return;
        dropLevelIndent(pPr, paragraph.parentBody.package_);
        writeRecordedLevel(pPr);
        pruneParagraphProperties(paragraph.p);
        return;
      }
      case 'row':
        // a rejected deletion keeps the row, so its content comes back too (w:delText to w:t,
        // the w:del unwrapped, the deleted marks dropped); a rejected insertion takes it away
        if (t.row === 'del') { delete t.tr.value.trPr?.del; pruneRowProperties(t.tr.value); applyInner(t.inner, 'reject'); }
        else removeRow(t);
        return;
      case 'group':
        resolvePieces(t.pieces, 'reject');
        return;
      case 'tableProperties':
        rejectTable(t.tbl.value);
        return;
      case 'cell':
        if (t.cell === 'del') delete t.tc.value.tcPr?.cellDel; else removeCell(t.tc, t.owner, t.tr);
        return;
      case 'markProperties':
        restoreMarkProperties(this.requireParagraph().p, t.value);
        return;
      case 'sectionProperties':
        restoreSection(t.sectPr, t.value);
        return;
      case 'holder':
        // an insertion: the element goes, its content stays where it stood: what is left of it after the
        // pieces inside were rejected (nothing, for content inserted with it; check 30: reject all removes
        // the control, and an existing control, which has no markers, stays); a deletion: the markers go
        if (t.revision === 'ins') unwrapHolder(t);
        else removeHolderMarkers(t);
        return;
      case 'field':
        removeField(t, this.paragraph);
        return;
      case 'mathRun':
        resolveMathRun(t, t.revision === 'del');
        return;
      case 'mathStructure':
        resolveMathStructure(t, t.revision === 'del');
        return;
    }
  }

  /** The body the change is in. */
  private get body_(): Body | undefined {
    return this.paragraph?.parentBody ?? this.body;
  }

  /**
   * The paragraph a mark's change is on now: the one it was listed on, or the one that has joined it since, whose mark
   * that one's is (a field over both, taken away with a deletion before this in the group); undefined where it is resolved.
   */
  private markParagraph(): Pick<Paragraph, 'container' | 'element' | 'p'> | undefined {
    const t = this.target;
    const listed = this.paragraph;
    if (t.kind !== 'mark' || !listed) return undefined;
    if (listed.p.pPr?.rPr?.[t.mark] === t.value && currentOwner(listed.container, listed.element as Element).includes(listed.element as Element)) return listed;
    const pPr = parentOf(parentOf(t.value)) as wml.PPr | undefined;
    const p = parentOf(pPr) as wml.P | undefined;
    if (!p || typeNameOf(p) !== 'org_docx4j_wml.P' || p.pPr !== pPr || pPr?.rPr?.[t.mark] !== t.value) return undefined;
    const holder = parentOf(p);
    const container = holder && childrenOf(holder);
    const element = container?.find((el) => el.value === p) as Element<wml.P> | undefined;
    return container && element ? { container, element, p } : undefined;
  }

  /** The package the change is in, which keeps the notes whose references it took away. */
  private get package_(): unknown {
    return this.body_?.package_;
  }

  private requireParagraph(): Paragraph {
    if (!this.paragraph) throw new Docx4JException('This tracked change has no paragraph');
    return this.paragraph;
  }
}

// --- the operations ------------------------------------------------------------------------

/**
 * The text of a table row in one of the two views, a line per paragraph (docx4j TextUtils, which
 * the builders' `textOf` is - but that reads the accepted view only, and a deleted row's content
 * is all `w:delText`).
 */
function rowText(tr: wml.Tr, view: 'accepted' | 'original'): string {
  // Office JS's text for a row: its cells with a tab between them, then `\r\n`; a cell's paragraphs
  // with `\r` between them, a nested table's rows each with their own `\r\n` and no separator of their
  // own (checks 30 and 31: "row one\r\n", "nested\r\nouter cell\r\n")
  const cellText = (tc: wml.Tc): string => {
    let out = '';
    let afterParagraph = false;
    for (const el of childrenOf(tc) ?? []) {
      const tn = typeNameOf(el);
      if (tn === 'org_docx4j_wml.P') {
        out += (afterParagraph ? '\r' : '') + textOfView(el.value as object, { view, characters: 'textOf' });
        afterParagraph = true;
      } else if (tn === 'org_docx4j_wml.Tbl') {
        for (const row of rowsOf(el.value as wml.Tbl, 'read')) out += rowText(row.element.value, view);
        afterParagraph = false;
      } else if (typeof el.value === 'object' && el.value !== null) {
        // a block control or custom XML element, or a kept mc:AlternateContent's selected branch (CR-013
        // phase 2): what it holds, as if it were not there
        for (const inner of childrenOf(el.value, 'read') ?? []) {
          if (typeNameOf(inner) === 'org_docx4j_wml.P') { out += (afterParagraph ? '\r' : '') + textOfView(inner.value as object, { view, characters: 'textOf' }); afterParagraph = true; }
        }
      }
    }
    return out;
  };
  return cellsOf(tr, 'read').map((cell) => cellText(cell.element.value)).join('\t') + '\r\n';
}

/** The changes inside a row, last first, so that a paragraph join never disturbs one still to do. */
function applyInner(inner: TrackedChange[], what: 'accept' | 'reject'): void {
  for (let i = inner.length - 1; i >= 0; i--) inner[i]![what]();
}

/**
 * Word records a list paragraph's indent in `w:pPrChange` even where the list level gives it, and on
 * reject writes no indent back: it restored "The first numbered item." to its numbered list with no
 * `w:ind`, where the change recorded `left=720 hanging=360`, the level's own (`test/README.md` check
 * 18, `reject-all.docx`, section 9), and check 25's level-0 items with none where it recorded only
 * `hanging=360`, part of the level's `left=720 hanging=360` (`25b-bullets-reject.docx`; CR-002
 * section 29). So a restored `w:ind` whose every attribute is the level's is dropped, leaving the level
 * to give it; one with an attribute of its own - a genuinely direct indent - is restored. The numbering
 * part must have been read (`await pkg.getBody()` or `getPropertyResolver()` reads it); when it has
 * not, the recorded indent is restored as it was.
 */
function dropLevelIndent(pPr: wml.PPr, package_: unknown): void {
  const numPr = pPr.numPr;
  const ind = pPr.ind;
  if (!numPr || !ind) return;
  const part = (package_ as { numberingDefinitionsPart?: { getInd(numPr: wml.PPrBase.NumPr): wml.PPrBase.Ind | undefined } } | undefined)?.numberingDefinitionsPart;
  let level: wml.PPrBase.Ind | undefined;
  try {
    level = part?.getInd(numPr);
  } catch {
    return;                                                             // not read: nothing to compare with
  }
  if (!level || !indentWithin(ind, level)) return;
  delete pPr.ind;
}

/**
 * A restored `w:numPr` that names a list but no level is at level 0, and Word writes the 0: it
 * restored the level recorded, not the current one, when the two differed (check 25's
 * `25e-bullet-demote.docx`, recorded `numId 1` alone and current `ilvl 1`, rejected to `ilvl 0,
 * numId 1`), and wrote `w:ilvl="0"` every time the record had none (check 18's section 9, 25b, 25f;
 * CR-002 section 29).
 */
function writeRecordedLevel(pPr: wml.PPr): void {
  const numPr = pPr.numPr;
  if (!numPr?.numId || Number(numPr.numId.val) === 0 || numPr.ilvl) return;
  numPr.ilvl = { TYPE_NAME: 'org_docx4j_wml.PPrBase.NumPr.Ilvl', val: 0 };
  linkParents(numPr.ilvl, numPr);
}

/**
 * The properties a rejected `w:pPrChange` gives a paragraph, new, the paragraph and its `w:pPr` untouched, for a view of
 * the document as Reject All leaves it (`ResolvedView`): the recorded ones by this file's rules on a list paragraph, and
 * the mark's formatting as its own `w:rPrChange` recorded it. `pPr` itself where it records neither.
 */
export function rejectedPPr(pPr: wml.PPr, package_: unknown): wml.PPr {
  const change = pPr.pPrChange;
  const mark = pPr.rPr?.rPrChange;
  if (!change && !mark) return pPr;
  let restored: wml.PPr;
  if (change) {
    restored = restoredPPr(pPr, change.pPr);
    dropLevelIndent(restored, package_);
    writeRecordedLevel(restored);
  } else {
    restored = { ...pPr } as wml.PPr;
    delete (restored as { PARENT?: object }).PARENT;
  }
  if (mark) restored.rPr = restoredMark(pPr.rPr!, mark);
  return restored;
}

/** True when every attribute `ind` sets, `level` sets to the same value. */
function indentWithin(ind: wml.PPrBase.Ind, level: wml.PPrBase.Ind): boolean {
  const attributes = Object.entries(ind).filter(([key, value]) => key !== 'TYPE_NAME' && key !== 'PARENT' && value !== undefined);
  return attributes.length > 0 && attributes.every(([key, value]) => String((level as Record<string, unknown>)[key]) === String(value));
}

/**
 * A group's pieces resolved: its runs last first, then its marks last first, so that a paragraph join
 * never strands a piece still to do. Office JS and Word's Review tab resolve the group as one (checks
 * 22 and 23), and so, piece by piece, does this.
 */
export function resolvePieces(pieces: readonly TrackedChange[], what: 'accept' | 'reject'): void {
  const runs = pieces.filter((piece) => piece.target.kind !== 'mark');
  const marks = pieces.filter((piece) => piece.target.kind === 'mark');
  for (let i = runs.length - 1; i >= 0; i--) runs[i]![what]();
  for (let i = marks.length - 1; i >= 0; i--) marks[i]![what]();
}

/**
 * The list an element is in now: the list its `PARENT` keeps, else `owner` as the change was listed.
 * A piece listed inside a holder that was unwrapped since (its content moved out into the owner, check
 * 30) is still found, and so is a run whose paragraph was joined into the one before it: the joined
 * paragraph's own list still holds it, but is no longer in the document (CR-002 section 53).
 */
function currentOwner(owner: Element[], element: Element): Element[] {
  const parent = (element.value as { PARENT?: object } | undefined)?.PARENT;
  const actual = parent ? runItemsOf(parent) ?? childrenOf(parent) : undefined;
  return actual?.includes(element) ? actual : owner;
}

function remove(owner: Element[], element: Element): void {
  const list = currentOwner(owner, element);
  const i = list.indexOf(element);
  if (i < 0) return;
  discarding(element);
  list.splice(i, 1);
}

// --- what goes with removed content: notes (CR-002 section 44), bookmarks (45), relationships and parts (46) ---

/** The ids of the footnotes and endnotes whose references removed content took with it. */
export interface NoteRemovals { footnote: Set<number>; endnote: Set<number> }

/**
 * A resolution in progress: where `discarding` records the notes (its package's `pendingNoteRemovals`),
 * the tree its bookmarks are read in (the change's part), those bookmarks as they were before the first
 * removal, the part the change is in, the relationship ids of that part the removed content held, and
 * the comments to judge once the joins are made (`removeRevision`), with the body each is in.
 */
interface Resolution {
  notes: NoteRemovals | undefined;
  root: object | undefined;
  before?: Map<string, BookmarkState>;
  part: Part | undefined;
  relationships?: Set<string>;
  comments?: Map<number, Body>;
  /** The fields deleted in part of each list of blocks, found when first asked for: `fieldsGoingWith`. */
  fields?: Map<Element[], PartlyDeletedFields>;
  /** Paragraphs whose inserted mark was rejected: judged once the rest is resolved (`settleEndParagraph`). */
  ends?: Set<wml.P>;
  /** Paragraphs whose mark went with text in them and a block control next: judged at the end, when that text may have gone too. */
  beforeControls?: Set<wml.P>;
  /** The body resolved, and the comments whose reference or range marker the removed content held (docx4j's `Removals` candidates). */
  body?: Body;
  commentCandidates?: Set<number>;
}

let resolution: Resolution | undefined;

/**
 * Runs `resolve`, then takes away what went with the content it removed:
 * - **Notes**: Word took a footnote from the notes part when its reference went with the content
 *   around it, accepting a deletion and rejecting an insertion alike (the editor's `review-for-word`
 *   saves, Word 15 and Word 2010); the entries go when the package is saved
 *   (`WordprocessingMLPackage.pendingNoteRemovals`).
 * - **Bookmarks**: Word removed a bookmark whole when its end went with a deletion it accepted, and
 *   when the insertion it was put around went with a reject (docx4j CR-043's probe, C11 and C11b, Word
 *   16.0.20326). docx4j's rule from the two (its CR-043 section 3.2) is followed here: a bookmark with a
 *   marker in removed content goes whole, its other marker too, even with content left beside it; so
 *   does one with content between its markers that is left with none, a deletion it was around accepted
 *   among them (U15); and one that was empty before, as `_GoBack` is, stays. Those three are not measured.
 * - **Relationships and parts**: Word's saves kept no part the resolved content alone referenced. A
 *   picture deleted and accepted, or inserted and rejected, took its image part (docx4j CR-043's probe,
 *   C05 and C04), and a section break deleted and accepted took the headers and footers of the section
 *   it ended (C06: six of each became three). docx4j's rule (its CR-043 section 3.2, D7) is followed: a
 *   relationship of the change's part that the removed content referenced, through any `r:` attribute,
 *   goes when nothing left in the part references it; its part goes when no relationship in the package
 *   targets it any more, and what that part alone related to goes with it. The kinds beyond pictures,
 *   headers and footers (charts, OLE objects, `v:imagedata`) are docx4j's reading, not measured.
 * - **Comments**: a comment `removeRevision` left with its range's start and end in different paragraphs
 *   goes whole when the joins have brought them into one list with nothing with text between
 *   (`settleSpanningComments`; CR-002 section 54).
 * A change resolved inside another's (a row's cells, a group's pieces, `acceptAll`'s changes) shares the
 * outer resolution, so the bookmarks are read twice for the lot, and not at all when nothing is removed.
 */
export function resolving(pkg: unknown, body: Body | undefined, resolve: () => void): void {
  const notes = (pkg as { pendingNoteRemovals?: NoteRemovals } | undefined)?.pendingNoteRemovals;
  const root = storyRootOf(body);
  const outer = resolution;
  if (outer) {
    outer.root ??= root;
    outer.part ??= body?.part;
    outer.body ??= body;
    const previous = outer.notes;
    outer.notes = notes ?? previous;
    try {
      resolve();
    } finally {
      outer.notes = previous;
    }
    return;
  }
  resolution = { notes, root, part: body?.part };
  if (body) resolution.body = body;
  try {
    resolve();
    const done = resolution;
    for (const p of done.ends ?? []) settleEndParagraph(p);
    for (const p of done.beforeControls ?? []) settleBeforeControl(p);
    if (done.comments?.size) settleSpanningComments(done.comments);
    if (done.commentCandidates?.size && done.root && done.body) settleCommentAnchors(done.root, done.body, done.commentCandidates);
    if (done.root && done.before) dropBookmarksBroken(done.root, done.before);
    if (done.part && done.relationships?.size) dropRelationshipsUnused(done.part, done.relationships);
  } finally {
    resolution = undefined;
  }
}

/** The tree a body's bookmarks are read in: its part's, so a marker in another cell or paragraph is found. */
function storyRootOf(body: Body | undefined): object | undefined {
  if (!body) return undefined;
  return body.part?.isUnmarshalled ? body.part.contents as object : body.container;
}

/**
 * Called before content is removed (or a paragraph mark joins two): records its notes, the relationships
 * it references, and the bookmarks as they stand. `properties` is a paragraph's `w:pPr` that a join drops,
 * whose `w:sectPr` references its section's headers and footers.
 */
function discarding(element?: Element, properties?: unknown): void {
  if (!resolution) return;
  if (resolution.root) resolution.before ??= bookmarksIn(resolution.root);
  if (element && resolution.notes) noteReferencesIn(element, resolution.notes);
  if (element) commentAnchorsIn(element, (resolution.commentCandidates ??= new Set()));
  if (resolution.part && (element || properties)) {
    const into = (resolution.relationships ??= new Set());
    if (element) relationshipIdsIn(element, into);
    if (properties) relationshipIdsIn(properties, into);
  }
}

/** A bookmark as a tree holds it: which of its markers stand, and whether content stands between them. */
interface BookmarkState { start: boolean; end: boolean; filled: boolean }

const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

/** Run content that is something in the text: a character, a drawing, a field character, a note's reference. */
const FILLS = new Set(['tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen', 'sym', 'ptab', 'drawing', 'pict', 'object',
  'fldChar', 'footnoteReference', 'endnoteReference', 'commentReference', 'footnoteRef', 'endnoteRef', 'annotationRef',
  'separator', 'continuationSeparator', 'pgNum', 'dayShort', 'monthShort', 'yearShort', 'dayLong', 'monthLong', 'yearLong',
  'contentPart', 'ruby']);

/** Of those, the ones that can hold a story of their own (a text box), and so bookmarks: walked into. */
const HOLDS_CONTENT = new Set(['drawing', 'pict', 'object', 'ruby', 'contentPart']);

const TEXTS = new Set(['t', 'delText', 'instrText', 'delInstrText']);

/** Properties, which hold no bookmark and no content: not walked. */
const PROPERTIES = new Set(['PARENT', 'TYPE_NAME', 'name', 'otherAttributes', 'pPr', 'rPr', 'tblPr', 'tblPrEx', 'tblGrid', 'trPr', 'tcPr', 'sectPr', 'sdtPr', 'sdtEndPr']);

/**
 * Every bookmark in a tree, by id, in document order. Deleted and inserted content both count as
 * content, and so does a paragraph's mark, so a bookmark over a paragraph boundary is not empty.
 */
function bookmarksIn(root: object): Map<string, BookmarkState> {
  const marks = new Map<string, BookmarkState>();
  let open: BookmarkState[] = [];
  const fill = (): void => { for (const state of open) state.filled = true; open = []; };
  const visit = (o: unknown): void => {
    if (typeof o !== 'object' || o === null) return;
    if (Array.isArray(o)) { for (const item of o) visit(item); return; }
    const el = o as Element;
    const local = el.name?.localPart;
    if (local === 'bookmarkStart' || local === 'bookmarkEnd') {
      const id = String((el.value as { id?: unknown } | undefined)?.id);
      let state = marks.get(id);
      if (!state) marks.set(id, state = { start: false, end: false, filled: false });
      if (local === 'bookmarkStart') { state.start = true; open.push(state); }
      else { state.end = true; open = open.filter((other) => other !== state); }
      return;
    }
    if (local !== undefined && (el.name.namespaceURI === W_NS || el.name.namespaceURI === MATH_NS)) {
      if (TEXTS.has(local)) {
        if (String((el.value as { value?: unknown } | undefined)?.value ?? '') !== '') fill();
        return;
      }
      if (FILLS.has(local)) {
        fill();
        if (!HOLDS_CONTENT.has(local)) return;
      }
    }
    for (const key in o) if (!PROPERTIES.has(key)) visit((o as Record<string, unknown>)[key]);
    if ((o as { TYPE_NAME?: string }).TYPE_NAME === 'org_docx4j_wml.P') fill();
  };
  visit(root);
  return marks;
}

/**
 * The bookmarks whole before and broken now - a marker gone, or emptied - taken away, both markers.
 * One broken already, or gone whole with the content it was in, is left as it is.
 */
function dropBookmarksBroken(root: object, before: Map<string, BookmarkState>): void {
  if (before.size === 0) return;
  const after = bookmarksIn(root);
  const drop = new Set<string>();
  for (const [id, was] of before) {
    if (!was.start || !was.end) continue;
    const now = after.get(id);
    if (!now) continue;
    if (!now.start || !now.end || (was.filled && !now.filled)) drop.add(id);
  }
  if (drop.size === 0) return;
  const visit = (o: unknown): void => {
    if (typeof o !== 'object' || o === null) return;
    if (Array.isArray(o)) {
      for (let i = o.length - 1; i >= 0; i--) {
        const el = o[i] as Element | undefined;
        const local = el?.name?.localPart;
        if ((local === 'bookmarkStart' || local === 'bookmarkEnd') && drop.has(String((el!.value as { id?: unknown } | undefined)?.id))) o.splice(i, 1);
        else visit(el);
      }
      return;
    }
    for (const key in o) if (!PROPERTIES.has(key)) visit((o as Record<string, unknown>)[key]);
  };
  visit(root);
}

/**
 * Queues the notes whose references `removed` holds to go when the package is saved, as a resolution's
 * removals go: what a range deleted untracked takes with it (CR-014 phase 2; check 52 case 12, where Word took
 * the footnote out of `footnotes.xml` with its reference). A note goes only where no reference to it stands
 * by then (`flushPendingNoteRemovals`), so content queued and then kept costs nothing.
 */
export function queueNoteRemovals(pkg: unknown, removed: unknown): void {
  const notes = (pkg as { pendingNoteRemovals?: NoteRemovals } | undefined)?.pendingNoteRemovals;
  if (notes) noteReferencesIn(removed, notes);
}

/** Adds the ids of the `w:footnoteReference` and `w:endnoteReference` elements anywhere in a tree to `into`. */
function noteReferencesIn(tree: unknown, into: NoteRemovals): void {
  const visit = (o: unknown): void => {
    if (typeof o !== 'object' || o === null) return;
    if (Array.isArray(o)) { for (const item of o) visit(item); return; }
    const local = (o as { name?: { localPart?: string } }).name?.localPart;
    if (local === 'footnoteReference' || local === 'endnoteReference') {
      const id = Number(((o as { value?: { id?: unknown } }).value)?.id);
      if (Number.isInteger(id)) into[local === 'footnoteReference' ? 'footnote' : 'endnote'].add(id);
      return;
    }
    for (const [key, value] of Object.entries(o)) if (key !== 'PARENT') visit(value);
  };
  visit(tree);
}

/**
 * The notes `pending` holds that `flushPendingNoteRemovals` will take away: those whose reference no
 * longer stands in the main document's tree. A listing of every story leaves them out, as docx4j's,
 * which removes them when its resolution ends, does (CR-011).
 */
export function notesGoing(mainTree: unknown, pending: NoteRemovals): NoteRemovals {
  const standing: NoteRemovals = { footnote: new Set(), endnote: new Set() };
  if (pending.footnote.size + pending.endnote.size > 0) noteReferencesIn(mainTree, standing);
  return {
    footnote: new Set([...pending.footnote].filter((id) => !standing.footnote.has(id))),
    endnote: new Set([...pending.endnote].filter((id) => !standing.endnote.has(id))),
  };
}

/** What `flushPendingNoteRemovals` needs of the main document part. */
interface NotesHost {
  getContents(): Promise<unknown>;
  footnotesPart?: Part & { getContents(): Promise<wml.CTFootnotes> };
  endnotesPart?: Part & { getContents(): Promise<wml.CTEndnotes> };
}

/** Where a removed note's own content goes on to: the package's queues (`WordprocessingMLPackage`). */
interface NoteRemovalHost {
  pendingCommentRemovals?: Set<number>;
  pendingRelationshipRemovals?: RelationshipRemovals;
}

/**
 * The notes `pending` holds taken out of the notes parts, each unless a reference to it still stands in
 * the main document (an accepted move keeps the reference its source had, say); then `pending` is
 * empty. A note's entry goes, Word's separators never: their ids are never referenced. The notes parts
 * are read only when something is pending, so a save with none leaves them untouched. Word's own save
 * also renumbers the notes left (the editor's `review-for-word` saves); their ids stay here.
 *
 * What a removed note held goes on with it, as docx4j's `Removals.flush` takes it (CR-002 section 50,
 * docx4j's reading, not measured): the relationships its content referenced (a picture's image) are
 * queued on `host` for the notes part, to go when nothing else uses them, and a comment whose reference
 * was in it is queued for removal, its anchor being gone.
 */
export async function flushPendingNoteRemovals(main: NotesHost, pending: NoteRemovals, host?: NoteRemovalHost): Promise<void> {
  if (pending.footnote.size === 0 && pending.endnote.size === 0) return;
  const standing: NoteRemovals = { footnote: new Set(), endnote: new Set() };
  noteReferencesIn(await main.getContents(), standing);
  const prune = (part: Part, notes: wml.CTFtnEdn[] | undefined, ids: Set<number>, kept: Set<number>): void => {
    if (!notes) return;
    const released = new Set<string>();
    for (let i = notes.length - 1; i >= 0; i--) {
      const note = notes[i]!;
      if ((note.type === undefined || note.type === 'normal') && ids.has(Number(note.id)) && !kept.has(Number(note.id))) {
        relationshipIdsIn(note.content, released);
        if (host?.pendingCommentRemovals) commentReferencesIn(note.content, host.pendingCommentRemovals);
        notes.splice(i, 1);
      }
    }
    queueRelationshipRemovals(host?.pendingRelationshipRemovals, part, released);
  };
  if (pending.footnote.size > 0 && main.footnotesPart) prune(main.footnotesPart, (await main.footnotesPart.getContents()).footnote, pending.footnote, standing.footnote);
  if (pending.endnote.size > 0 && main.endnotesPart) prune(main.endnotesPart, (await main.endnotesPart.getContents()).endnote, pending.endnote, standing.endnote);
  pending.footnote.clear();
  pending.endnote.clear();
}

/** Adds the ids of the `w:commentReference` elements anywhere in a tree to `into`. */
export function commentReferencesIn(tree: unknown, into: Set<number>): void {
  const visit = (o: unknown): void => {
    if (typeof o !== 'object' || o === null) return;
    if (Array.isArray(o)) { for (const item of o) visit(item); return; }
    if ((o as { name?: { localPart?: string } }).name?.localPart === 'commentReference') {
      const id = Number(((o as { value?: { id?: unknown } }).value)?.id);
      if (Number.isInteger(id)) into.add(id);
      return;
    }
    for (const [key, value] of Object.entries(o)) if (key !== 'PARENT') visit(value);
  };
  visit(tree);
}

/** A holder's deletion accepted: the markers go, and the element with what it holds. */
function removeHolder(t: Extract<TrackedChangeTarget, { kind: 'holder' }>): void {
  removeHolderMarkers(t);
  remove(t.owner, t.holder);
}

/** A holder's four insertion (or deletion) markers taken away; the element stays. */
function removeHolderMarkers(t: Extract<TrackedChangeTarget, { kind: 'holder' }>): void {
  remove(t.owner, t.outer[0]);
  remove(t.owner, t.outer[1]);
  const items = holderItemsOf(t.holder.value as object) ?? [];
  remove(items, t.inner[0]);
  remove(items, t.inner[1]);
}

/** A holder's insertion rejected: the markers go, and its content takes its place in the owner. */
function unwrapHolder(t: Extract<TrackedChangeTarget, { kind: 'holder' }>): void {
  removeHolderMarkers(t);
  const owner = currentOwner(t.owner, t.holder);
  const i = owner.indexOf(t.holder);
  if (i < 0) return;
  const items = holderItemsOf(t.holder.value as object) ?? [];
  const moved = items.splice(0);                                       // the holder keeps nothing
  owner.splice(i, 1, ...moved);
  linkParents(moved, (t.holder.value as { PARENT?: object }).PARENT);
}

/**
 * The insertion of a content control or custom XML element, when `items[i]` is a
 * `w:customXmlInsRangeStart` and what follows is Word's form for one (check 30): the element, whose
 * content starts with that marker's `w:customXmlInsRangeEnd` and ends with a second start, and that
 * one's end right after the element; or its deletion, the same form of `w:customXmlDelRangeStart` and
 * `End` (check 54). Anything else is not one (a marker on its own is left alone).
 */
export function holderChangeAt(items: Element[], i: number, paragraph: Paragraph | undefined, body?: Body): TrackedChange | undefined {
  const start = items[i]!;
  const revision = start.name?.localPart === 'customXmlInsRangeStart' ? 'ins' : start.name?.localPart === 'customXmlDelRangeStart' ? 'del' : undefined;
  if (!revision) return undefined;
  const [startName, endName] = revision === 'ins' ? ['customXmlInsRangeStart', 'customXmlInsRangeEnd'] : ['customXmlDelRangeStart', 'customXmlDelRangeEnd'];
  const holder = items[i + 1];
  const outerEnd = items[i + 2];
  if (!holder || !outerEnd || !HOLDER_TYPES.has(typeNameOf(holder) ?? '') || outerEnd.name?.localPart !== endName) return undefined;
  const inner = childrenOf(holder.value as object) ?? [];
  const innerEnd = inner[0];
  const innerStart = inner[inner.length - 1];
  if (inner.length < 2 || !innerEnd || !innerStart || innerEnd.name?.localPart !== endName || innerStart.name?.localPart !== startName) return undefined;
  const idOf = (marker: Element): unknown => (marker.value as { id?: unknown }).id;
  if (idOf(innerEnd) !== idOf(start) || idOf(outerEnd) !== idOf(innerStart)) return undefined;
  return new TrackedChange({ kind: 'holder', revision, holder, owner: items, outer: [start, outerEnd], inner: [innerEnd, innerStart], value: start.value as wml.CTTrackChange }, paragraph, body);
}

/**
 * An inserted field rejected (Word's form, check 30 `field-inserted`): the `w:ins` pieces and the plain
 * runs between them go, last first so that a comment's range is judged once the field's text is gone;
 * a bookmark, a comment's range or a proofing mark between them stays where it stood.
 */
function removeField(t: Extract<TrackedChangeTarget, { kind: 'field' }>, paragraph: Paragraph | undefined): void {
  for (let i = t.span.length - 1; i >= 0; i--) {
    const el = t.span[i]!;
    if (revisionKindOf(el) === 'ins') removeRevision({ kind: 'run', revision: 'ins', element: el, owner: currentOwner(t.owner, el), value: el.value as wml.CTTrackChange }, paragraph);
    else if (typeNameOf(el) === 'org_docx4j_wml.R') remove(t.owner, el);
  }
}

/**
 * Word's form for a field inserted under tracking, when `items[i]` starts it: a `w:ins` that opens a
 * field (a `w:fldChar` begin it does not end), then plain runs - the separator and the result - and
 * markers, then a `w:ins` by the same author in which that field ends (check 30, `field-inserted`:
 * begin and instruction in one, the end run in the other). Another revision, a run whose formatting
 * changed, a run holder, or a field that ends in a plain run is not this form, and is listed as before.
 * A field wholly inside one `w:ins` needs nothing of this: that `w:ins` already takes it whole.
 */
export function insertedFieldAt(items: Element[], i: number, paragraph: Paragraph | undefined): TrackedChange | undefined {
  const first = items[i]!;
  if (revisionKindOf(first) !== 'ins') return undefined;
  const author = (first.value as wml.CTTrackChange).author;
  let depth = 0;
  // the fldChars of an element's runs in order: 'closed' when the field the span opened ends
  const scan = (el: Element): 'open' | 'closed' | 'other' => {
    const runs = typeNameOf(el) === 'org_docx4j_wml.R' ? [el] : runItemsOf(el.value as object) ?? [];
    for (const run of runs) {
      if (typeNameOf(run) !== 'org_docx4j_wml.R') continue;
      for (const item of (run.value as wml.R).content ?? []) {
        if ((item as Element).name?.localPart !== 'fldChar') continue;
        const type = ((item as Element).value as wml.FldChar).fldCharType;
        if (type === 'begin') depth++;
        else if (type === 'end') {
          depth--;
          if (depth < 0) return 'other';
          if (depth === 0) return 'closed';
        }
      }
    }
    return 'open';
  };
  if (scan(first) !== 'open' || depth === 0) return undefined;
  for (let j = i + 1; j < items.length; j++) {
    const el = items[j]!;
    const kind = revisionKindOf(el);
    if (kind === 'ins') {
      if ((el.value as wml.CTTrackChange).author !== author) return undefined;
      const state = scan(el);
      if (state === 'other') return undefined;
      if (state === 'closed') return new TrackedChange({ kind: 'field', span: items.slice(i, j + 1), owner: items, value: first.value as wml.CTTrackChange }, paragraph);
      continue;
    }
    if (kind !== undefined) return undefined;
    const v = el.value;
    if (typeNameOf(el) === 'org_docx4j_wml.R') {
      if ((v as wml.R).rPr?.rPrChange || scan(el) !== 'open') return undefined;
      continue;
    }
    if (typeof v === 'object' && v !== null && runItemsOf(v)) return undefined;
  }
  return undefined;
}

/**
 * A row taken away, and its table with it when it was the last: a table has no revision of its own,
 * so one whose rows were all inserted was inserted, and one whose rows were all deleted was deleted.
 * A `w:tbl` left with no rows is not a table any more (CR-002 section 37).
 */
function removeRow(t: Extract<TrackedChangeTarget, { kind: 'row' }>): void {
  remove(t.owner, t.tr as Element);
  // a row in any branch of a kept row-level mc:AlternateContent keeps the table (CR-013 phase 2, docx4j's
  // Lister.hasRows): counted over the selected branch alone, the table went with every branch's rows
  if (t.table && rowsOf(t.table.element.value, 'every').length === 0) remove(t.table.container, t.table.element as Element);
}

/**
 * A revision taken away with its runs - a rejected insertion, an accepted deletion - and the comments
 * on it, as Word 365 resolves them (CR-002 section 54; docx4j CR-043 section 15, `Resolver.removeRevision`):
 * a comment whose range start was inside the revision, or whose markers lie either side of it in its
 * list, goes whole - markers, reference run and entry - once nothing with text is left in its range.
 * - Word writes a comment's range start inside the `w:ins` of the text it is on; current Word removed
 *   the comment with that text (check 32: rejecting the insertion, rejecting all, and accepting the
 *   deletion in the same shape).
 * - Every marker outside the revision (this package's own form before 0.3.1, a tracker's that wraps
 *   only the text): Word 365's Reject All of the editor's `review-for-word.docx` and of docx4j-python's
 *   artefact 8, and its Accept All of a deletion (docx4j's U21), removed the comment whole too. Word
 *   2010 and Word 15 kept it, its range markers dropped, which was the rule here until section 54.
 * - A range whose start and end are in different paragraphs is judged when the resolution ends, once
 *   the paragraph marks taken away have joined what is left (`resolving`): Word 365's Reject All of two
 *   inserted paragraphs commented whole removed the comment (docx4j's U23). A range still crossing a
 *   paragraph mark stays (docx4j's U24, not measured).
 * The markers and the reference go now, the entries in the comment parts when the comments are next
 * read or the package saved (`pendingCommentRemovals`). A comment with text left in its range keeps its
 * markers where the text was (not measured), and so does one whose range was empty before.
 */
function removeRevision(t: Extract<TrackedChangeTarget, { kind: 'run' }>, paragraph: Paragraph | undefined): void {
  const owner = currentOwner(t.owner, t.element);
  const i = owner.indexOf(t.element);
  if (i < 0) return;
  const kept = (runItemsOf(t.element.value as object) ?? []).filter((item) => item.name?.localPart === 'commentRangeStart' || item.name?.localPart === 'commentRangeEnd');
  // the comments whose range held the revision: a start inside it (Word's form); a start before it
  // with its end after it (the markers beside the runs) or in another paragraph; an end after it with
  // its start in another paragraph
  const inside = new Set<unknown>(kept.filter((m) => m.name?.localPart === 'commentRangeStart').map(commentIdOf));
  const outside = new Set<unknown>();
  for (let s = 0; s < i; s++) {
    const el = owner[s]!;
    if (el.name?.localPart !== 'commentRangeStart') continue;
    const id = commentIdOf(el);
    if (markerAt(owner, s + 1, owner.length, 'commentRangeEnd', id) < 0 || markerAt(owner, i + 1, owner.length, 'commentRangeEnd', id) >= 0) outside.add(id);
  }
  for (let e = i + 1; e < owner.length; e++) {
    const el = owner[e]!;
    if (el.name?.localPart === 'commentRangeEnd' && markerAt(owner, 0, e, 'commentRangeStart', commentIdOf(el)) < 0) outside.add(commentIdOf(el));
  }
  discarding(t.element);
  owner.splice(i, 1, ...kept);
  linkParents(kept, (t.element.value as { PARENT?: object }).PARENT);
  const body = paragraph?.parentBody;
  if (!body) return;
  for (const id of [...inside, ...outside]) {
    const start = markerAt(owner, 0, owner.length, 'commentRangeStart', id);
    if (start < 0 || markerAt(owner, start + 1, owner.length, 'commentRangeEnd', id) < 0) {
      if (resolution) (resolution.comments ??= new Map()).set(id as number, body);   // start and end in different paragraphs
    } else if (rangeIsEmpty(owner, owner[start]!, id as number)) {
      removeCommentWhole(body, id as number);
    }
  }
}

const commentIdOf = (el: Element): unknown => (el.value as { id?: unknown } | undefined)?.id;

/** The index in `list`, from `from` up to `to`, of a comment's range start or end (`local`), or -1. */
function markerAt(list: Element[], from: number, to: number, local: 'commentRangeStart' | 'commentRangeEnd', id: unknown): number {
  for (let i = from; i < to; i++) if (list[i]!.name?.localPart === local && commentIdOf(list[i]!) === id) return i;
  return -1;
}

/** A comment taken away: its markers and reference run now, its entries when the comments are next read or the package saved. */
function removeCommentWhole(body: Body, id: number): void {
  removeMarkers(body.container, id);
  const pkg = body.package_ as { pendingCommentRemovals?: Set<number> } | undefined;
  pkg?.pendingCommentRemovals?.add(id);
}

/**
 * The comments `removeRevision` left with their range's start and end in different lists, judged once
 * the resolution's joins are made (docx4j's `Removals.removeCommentIfEmptied`): one goes whole when its
 * start and end now stand in one list with nothing with text between them.
 */
function settleSpanningComments(comments: Map<number, Body>): void {
  for (const [id, body] of comments) {
    const list = listHolding(storyRootOf(body), (el) => el.name?.localPart === 'commentRangeStart' && commentIdOf(el) === id);
    if (!list) continue;
    const start = markerAt(list, 0, list.length, 'commentRangeStart', id);
    if (rangeIsEmpty(list, list[start]!, id)) removeCommentWhole(body, id);
  }
}

/**
 * The comments whose reference or range marker the resolution removed, judged once it ends, as docx4j's
 * `Removals.flush` judges its candidates (its CR-043; core-ts check 32): one whose reference no longer stands
 * anywhere in the story goes whole, since Word keeps no comment without one; one with its reference and half its
 * range left loses that half. A tracked deletion holds a comment's reference where it took one (CR-014 section
 * 12.6, Word's case 28), so accepting it takes the comment, as the untracked deletion does.
 */
function settleCommentAnchors(root: object, body: Body, candidates: Set<number>): void {
  const pending = (body.package_ as { pendingCommentRemovals?: Set<number> } | undefined)?.pendingCommentRemovals;
  const references = new Set<number>();
  const starts = new Set<number>();
  const ends = new Set<number>();
  forEachCommentAnchor(root, (name, id) => (name === 'commentReference' ? references : name === 'commentRangeStart' ? starts : ends).add(id));
  for (const id of candidates) {
    if (pending?.has(id)) continue;
    if (!references.has(id)) removeCommentWhole(body, id);
    else if (starts.has(id) !== ends.has(id)) removeRangeMarkers(root, id);
  }
}

/** Adds the ids of the comment references and range markers anywhere in a tree to `into`. */
function commentAnchorsIn(tree: unknown, into: Set<number>): void {
  forEachCommentAnchor(tree, (_name, id) => into.add(id));
}

/** Calls `found` for each comment reference, range start and range end anywhere in a tree. */
function forEachCommentAnchor(tree: unknown, found: (name: string, id: number) => void): void {
  const visit = (o: unknown): void => {
    if (typeof o !== 'object' || o === null) return;
    if (Array.isArray(o)) { for (const item of o) visit(item); return; }
    const name = (o as { name?: { localPart?: string } }).name?.localPart;
    if (name === 'commentReference' || name === 'commentRangeStart' || name === 'commentRangeEnd') {
      const id = Number(((o as { value?: { id?: unknown } }).value)?.id);
      if (Number.isInteger(id)) found(name, id);
      return;
    }
    for (const [key, value] of Object.entries(o)) if (key !== 'PARENT') visit(value);
  };
  visit(tree);
}

/** A comment's range markers taken out of a tree, its reference kept: what is left of half a range. */
function removeRangeMarkers(tree: unknown, id: number): void {
  const visit = (o: unknown): void => {
    if (typeof o !== 'object' || o === null) return;
    if (Array.isArray(o)) {
      for (let i = o.length - 1; i >= 0; i--) {
        const el = o[i] as Element | undefined;
        const name = el?.name?.localPart;
        if ((name === 'commentRangeStart' || name === 'commentRangeEnd') && commentIdOf(el!) === id) o.splice(i, 1);
        else visit(el);
      }
      return;
    }
    for (const [key, value] of Object.entries(o)) if (key !== 'PARENT') visit(value);
  };
  visit(tree);
}

/** The list under `root` (block, run and run-content lists, math's) holding an item `match` matches, or undefined. */
function listHolding(root: unknown, match: (el: Element) => boolean): Element[] | undefined {
  let found: Element[] | undefined;
  const seen = new Set<object>();
  const visit = (o: unknown): void => {
    if (found || typeof o !== 'object' || o === null || seen.has(o)) return;
    seen.add(o);
    if (Array.isArray(o)) {
      if (o.some((item) => typeof item === 'object' && item !== null && match(item as Element))) { found = o as Element[]; return; }
      for (const item of o) visit(item);
      return;
    }
    if ((o as { nodeType?: unknown }).nodeType !== undefined) return;   // a DOM node
    for (const key in o) if (key !== 'PARENT') visit((o as Record<string, unknown>)[key]);
  };
  visit(root);
  return found;
}

/** True when nothing with text stands between a comment's range start and its end in the same list. */
function rangeIsEmpty(owner: Element[], start: Element, id: number): boolean {
  const from = owner.indexOf(start);
  if (from < 0) return false;
  for (let i = from + 1; i < owner.length; i++) {
    const el = owner[i]!;
    if (el.name?.localPart === 'commentRangeEnd' && (el.value as { id?: unknown }).id === id) return true;
    if (hasText(el)) return false;
  }
  return false;                                                        // the end is elsewhere: text may be
}

function hasText(el: Element): boolean {
  const v = el.value;
  if (typeof v !== 'object' || v === null) return false;
  if (typeNameOf(el) === 'org_docx4j_wml.R') return ((v as wml.R).content ?? []).some((item) => itemTextOf(item as Element) !== undefined);
  const kind = revisionKindOf(el);
  if (kind === 'del' || kind === 'moveFrom') return false;             // deleted text is no text in the accepted view
  return (runItemsOf(v) ?? []).some(hasText);
}

/** A `w:ins` or `w:moveTo` accepted: its runs take its place. */
function unwrap(t: Extract<TrackedChangeTarget, { kind: 'run' }>): void {
  const owner = currentOwner(t.owner, t.element);
  const i = owner.indexOf(t.element);
  if (i < 0) return;
  // the revision keeps nothing, so a view listed inside it no longer finds its element there (section 53)
  const items = (runItemsOf(t.element.value as object) ?? []).splice(0);
  owner.splice(i, 1, ...items);
  const parent = (t.value as { PARENT?: object }).PARENT;
  for (const item of items) linkParents(item, parent);
}

/** A `w:del` or `w:moveFrom` rejected: its runs come back, with `w:delText` turned into `w:t`. */
function restoreDeleted(t: Extract<TrackedChangeTarget, { kind: 'run' }>): void {
  for (const item of runItemsOf(t.element.value as object) ?? []) {
    if (typeNameOf(item) === 'org_docx4j_wml.R') toRestoredText(item.value as wml.R);
  }
  unwrap(t);
}

function dropMark(paragraph: Pick<Paragraph, 'p'> | undefined, which: 'ins' | 'del'): void {
  if (!paragraph) return;
  const rPr = paragraph.p.pPr?.rPr;
  if (rPr) delete rPr[which];
  pruneParagraphProperties(paragraph.p);
}

/** The stories whose last paragraph Word's Reject All was seen to take (a body, a text box), and those read as they are: every other story's. */
const STORIES: ReadonlySet<string> = new Set(['org_docx4j_wml.Body', 'org_docx4j_wml.CTTxbxContent', 'org_docx4j_wml.Hdr', 'org_docx4j_wml.Ftr',
  'org_docx4j_wml.CTFtnEdn', 'org_docx4j_wml.Comments.Comment']);

/** Whether a paragraph stands directly in a story and ends no section of its own; docx4j `EndParagraphs.endsStory`. */
export function endsStory(p: wml.P): boolean {
  return STORIES.has(typeNameOf(parentOf(p)) ?? '') && !p.pPr?.sectPr;
}

/** Whether an emptied last paragraph goes when `before` is the block before it: something must be left that can be last. */
export function endGoesAfter(before: unknown, p: wml.P): boolean {
  const tn = typeNameOf(before);
  return tn === 'org_docx4j_wml.P' || (tn === 'org_docx4j_wml.Tbl' && typeNameOf(parentOf(p)) === 'org_docx4j_wml.Body');
}

/**
 * A story's last paragraph whose mark was inserted, that insertion rejected, once everything before it is resolved. Word's
 * Reject All (round core-ts-last-mark, CR-002 section 79) takes the paragraph away when nothing is left in it, after a
 * paragraph or, in the body, a table; with text left it stays, its own, with no paragraph properties. A cell and a content
 * control keep one empty paragraph. Measured in the body and a text box; a header, a footer, a note and a comment are read
 * alike. docx4j `EndParagraphs.settle`.
 */
function settleEndParagraph(p: wml.P): void {
  if (!endsStory(p)) return;
  const holder = parentOf(p)!;
  const list = childrenOf(holder);
  const at = list?.findIndex((el) => el.value === p) ?? -1;
  if (!list || at < 0 || list.slice(at + 1).some((el) => !isRangeMarker(el))) return;    // joined since, or not the last
  const emptied = !((p.content ?? []) as Element[]).some((item) => !isRangeMarker(item));
  let b = at - 1;
  while (b >= 0 && isRangeMarker(list[b]!)) b--;
  const before = b < 0 ? undefined : list[b]!.value;
  if (emptied && !endGoesAfter(before, p)) return;
  discarding(undefined, p.pPr);
  if (!emptied) { delete p.pPr; return; }
  // range markers it held, a bookmark's or a comment's end, stay where they stood
  const markers = ((p.content ?? []) as Element[]).splice(0);
  list.splice(at, 1);
  if (typeNameOf(before) === 'org_docx4j_wml.P') {
    ((before as wml.P).content ??= []).push(...(markers as never[]));
    linkParents(markers, before as object);
  } else {
    list.splice(at, 0, ...markers);
    linkParents(markers, holder);
  }
}

/**
 * A paragraph whose mark went while it held text, a block control next, once the rest is resolved: where its text went too,
 * by another author's change say, it goes as an emptied one does (check 54 case 9), as the view has it (CR-002 section 79.2).
 */
function settleBeforeControl(p: wml.P): void {
  const list = childrenOf(parentOf(p) ?? {});
  const at = list?.findIndex((el) => el.value === p) ?? -1;
  if (!list || at < 0 || ((p.content ?? []) as Element[]).some((item) => !isRangeMarker(item))) return;
  const next = list.slice(at + 1).find((el) => !isRangeMarker(el));
  if (!next || !HOLDER_TYPES.has(typeNameOf(next) ?? '')) return;
  discarding(undefined, p.pPr);
  list.splice(at, 1);
}

// --- a field deleted in part (CR-002 section 79) -------------------------------------------------

const parentOf = (value: unknown): object | undefined => (value as { PARENT?: object } | undefined)?.PARENT;

/** The fields with their begin or their end in this `w:del` that aren't deleted whole, which go whole when it is accepted. */
function fieldsGoingWith(del: Element, paragraph: Paragraph | undefined): readonly PartlyDeletedField[] {
  if (!paragraph || !holdsFieldEnds(del)) return [];
  const known = resolution ? (resolution.fields ??= new Map()) : new Map<Element[], PartlyDeletedFields>();
  let fields = known.get(paragraph.container);
  if (!fields) known.set(paragraph.container, (fields = partlyDeletedFieldsIn(paragraph.container)));
  return fields.get(del.value as object) ?? [];
}

/**
 * Before changes are accepted (resolve-all's pass, or one change with its pieces), the fields over several paragraphs that go
 * with them: a paragraph mark in or beside one is judged by what is next to it once the field, and any table in it, has gone.
 * docx4j `Resolver.fieldsOverParagraphs`. Every field is found before any is taken out: a deletion stays until its own turn,
 * and the marks left in it would pair with another field's.
 */
export function acceptFieldsOverParagraphs(changes: readonly TrackedChange[]): void {
  if (resolution) resolution.fields = new Map();
  const over: [PartlyDeletedField, Element][] = [];
  const visit = (change: TrackedChange): void => {
    const t = change.target;
    if (t.kind === 'group') t.pieces.forEach(visit);
    else if (t.kind === 'row' && t.row === 'ins') t.inner.forEach(visit);
    else if (t.kind === 'run' && t.revision === 'del') for (const field of fieldsGoingWith(t.element, change.paragraph)) if (field.over) over.push([field, t.element]);
  };
  changes.forEach(visit);
  for (let i = over.length - 1; i >= 0; i--) removeFieldWith(...over[i]!);
}

/** Takes a field away with the deletion that holds a mark of it, but for what is in that deletion, `accepted`, which goes by itself. */
function removeFieldWith(field: PartlyDeletedField, accepted: Element): void {
  const { items, blocks } = field;
  const before = field.blocksBeforeLast();
  for (const block of before) if (typeNameOf(block) !== 'org_docx4j_wml.P') remove(blocks, block);
  for (let i = items.length - 1; i >= 0; i--) {
    const item = items[i]!;
    if (item.del === accepted.value || (field.over && item.blocks !== blocks)) continue;   // the second: gone with its block
    if (!item.run) { remove(item.owner, item.item); continue; }
    // a run goes whole, unless something else is in it
    const at = item.owner.indexOf(item.item);
    if (at < 0) continue;
    discarding(item.item);
    item.owner.splice(at, 1);
    if (item.owner.length === 0) remove(item.runOwner!, item.run);
  }
  // what the field was all of goes too: a revision, and a link or control that is inside the field
  for (const item of items) {
    for (let h = item.holders.length - 1; h >= 0; h--) {
      const { holder, owner } = item.holders[h]!;
      if (holder === accepted || (runItemsOf(holder.value as object)?.length ?? 1) > 0) continue;
      if (revisionKindOf(holder) === undefined && field.holdsAnEnd(holder)) continue;
      remove(owner, holder);
    }
  }
  // last first: the paragraph that joins the next stands for both, so each takes what the ones after it have become
  for (let i = before.length - 1; i >= 0; i--) {
    const block = before[i]!;
    if (typeNameOf(block) === 'org_docx4j_wml.P') joinWithNext({ container: blocks, element: block as Element<wml.P>, p: block.value as wml.P });
  }
}

/**
 * docx4j AcceptTrackedChanges: the paragraph takes the next one's content and properties, so the
 * mark that survives is the next one's. Called when a deleted mark is accepted and when an
 * inserted one is rejected.
 *
 * With no paragraph next, a join never crosses a container's edge, and Word 365's Accept All (check 54 and the
 * text-left probe, docx4j CR-043 section 17) does one of four things: an emptied paragraph with a table or a
 * block control next goes; text left with a table next joins the table's first cell's first paragraph,
 * which keeps its properties; with a block control next it takes the control's first paragraph's
 * properties, nothing joined; a control's last paragraph keeps a bare mark. Else the mark is only dropped. An
 * inserted mark rejected with nothing after it is judged again when the rest is resolved (`settleEndParagraph`).
 *
 * Returns whether it joined the paragraph next.
 */
export function joinWithNext(paragraph: Pick<Paragraph, 'container' | 'element' | 'p'>): boolean {
  discarding();
  const container = currentOwner(paragraph.container, paragraph.element as Element);
  const i = container.indexOf(paragraph.element);
  // range markers between the two (a bookmark's end, a move's range end) go into the joined paragraph
  // where they stood, as docx4j's join (its CR-043, C10 and C10b) and Word's: found by CR-011's goldens
  let j = i + 1;
  while (i >= 0 && j < container.length && isRangeMarker(container[j]!)) j++;
  const next = i >= 0 ? container[j] : undefined;
  const p = paragraph.p;
  if (!next || typeNameOf(next) !== 'org_docx4j_wml.P') {
    // Word 365's Accept All where no paragraph follows (check 54 and the text-left probe; docx4j CR-043 section 17,
    // 29dbf5964 and e55a83b8e): a join never crosses a container's edge, and four shapes do something besides dropping
    // the mark, in docx4j's order
    const emptied = !(p.content ?? []).some((item) => !isRangeMarker(item as Element));
    const table = next !== undefined && typeNameOf(next) === 'org_docx4j_wml.Tbl';
    const control = next !== undefined && HOLDER_TYPES.has(typeNameOf(next) ?? '');
    if (i >= 0 && emptied && (table || control)) {
      // check 54 case 9, the probe's case 3: an emptied paragraph with a table or a block control next goes, which
      // then follows what came before
      discarding(undefined, p.pPr);
      container.splice(i, 1);
      return false;
    }
    if (i >= 0 && table) {
      // the probe's case 1: text left with a table next joins the table's first cell's first paragraph, at its front,
      // the range markers after it with it; that paragraph keeps its own properties
      const first = firstCellParagraphOf(next!.value as wml.Tbl);
      if (first) {
        const moved = [...(p.content ?? []).splice(0), ...container.slice(i + 1, j)] as Element[];
        (first.content ??= []).splice(0, 0, ...(moved as never[]));
        linkParents(moved, first);
        discarding(undefined, p.pPr);
        container.splice(i, j - i);
        return false;
      }
    }
    if (control) {
      // check 54 case 19, the probe's case 5: text left with a block control next: nothing joins, but the paragraph
      // takes the properties a join would have given it, the control's first paragraph's
      const first = firstParagraphOf(childrenOf(next!.value as object));
      if (first) {
        discarding(undefined, p.pPr);
        p.pPr = first.pPr ? deepCopy(first.pPr) as wml.PPr : undefined;
        if (p.pPr) linkParents(p.pPr, p); else delete p.pPr;
        if (resolution) (resolution.beforeControls ??= new Set()).add(p);
        return false;
      }
    }
    if (i >= 0 && next === undefined && SDT_CONTENTS.has((p as { PARENT?: { TYPE_NAME?: string } }).PARENT?.TYPE_NAME ?? '')) {
      // check 54 case 13, the probe's case 2: a control's last paragraph keeps a bare mark, its text with it, if any
      discarding(undefined, p.pPr);
      delete p.pPr;
      return false;
    }
    const rPr = p.pPr?.rPr;
    if (rPr) { delete rPr.ins; delete rPr.del; }
    pruneParagraphProperties(p);
    return false;
  }
  const nextP = next.value as wml.P;
  const content = (p.content ??= []);
  for (const item of container.slice(i + 1, j)) content.push(item as never);
  for (const item of (nextP.content ?? []).splice(0)) content.push(item as never);   // the next keeps nothing
  linkParents(content, p);
  discarding(undefined, p.pPr);                                        // a section break's sectPr goes with it
  p.pPr = nextP.pPr;
  if (p.pPr) linkParents(p.pPr, p);
  // The mark that survives is the next paragraph's, and so is the paragraph's identity: Word keeps the
  // second paragraph's w14:paraId when a mark goes (check 18's accept-all and reject-all, check 22's
  // 22-accept-whole; found by the editor's C5). Its w14:textId and session ids come with it; Word
  // writes a new textId, the text having changed, which Word will do again when it next saves.
  for (const key of PARAGRAPH_ATTRIBUTES) {
    const value = nextP[key];
    if (value === undefined) delete p[key]; else p[key] = value;
  }
  container.splice(i + 1, j - i);
  // a story's last paragraph judged once the rest is resolved is this one now, its mark being the one that survives
  if (resolution?.ends?.delete(nextP)) resolution.ends.add(p);
  if (resolution?.beforeControls?.delete(nextP)) resolution.beforeControls.add(p);
  return true;
}

/** A block-level control's content, which holds paragraphs. */
const SDT_CONTENTS: ReadonlySet<string> = new Set(['org_docx4j_wml.SdtContentBlock', 'org_docx4j_wml.CTSdtContentBlock']);

/** The first paragraph of a table's first cell, where a paragraph joining into the table lands; docx4j's `firstCellParagraph`. */
export function firstCellParagraphOf(tbl: wml.Tbl): wml.P | undefined {
  for (const row of (tbl.content ?? []) as Element[]) {
    if (typeNameOf(row) !== 'org_docx4j_wml.Tr') continue;
    for (const cell of ((row.value as wml.Tr).content ?? []) as Element[]) {
      if (typeNameOf(cell) !== 'org_docx4j_wml.Tc') continue;
      return firstParagraphOf((cell.value as wml.Tc).content as Element[] | undefined);
    }
    return undefined;
  }
  return undefined;
}

/** The first paragraph among a holder's blocks, before any table; docx4j's `firstParagraph`. */
function firstParagraphOf(items: Element[] | undefined): wml.P | undefined {
  for (const item of items ?? []) {
    const tn = typeNameOf(item);
    if (tn === 'org_docx4j_wml.P') return item.value as wml.P;
    if (tn === 'org_docx4j_wml.Tbl') return undefined;
  }
  return undefined;
}

/** A `w:p`'s own attributes, which go with its mark. */
const PARAGRAPH_ATTRIBUTES = ['paraId', 'textId', 'rsidDel', 'rsidP', 'rsidR', 'rsidRDefault', 'rsidRPr', 'noSpellErr'] as const;

/** A row's `w:trPr` with nothing left in it goes, as Word writes none (check 18's accept-all and reject-all). */
function pruneRowProperties(tr: wml.Tr): void {
  const trPr = tr.trPr;
  if (trPr && !trPr.ins && !trPr.del && !trPr.trPrChange && !(trPr.cnfStyleOrDivIdOrGridBefore?.length)) delete tr.trPr;
}

/** The span of a run-level revision in the paragraph's accepted text; collapsed for a deletion. */
function spanOf(paragraph: Paragraph, element: Element): [number, number] {
  // where the walk passes the element: a deletion stands there in the accepted text, before what follows it
  let at: number | undefined;
  const segs = paragraph.segments({ visit: (el, offset) => { if (el === element && at === undefined) at = offset; } });
  const inside = segs.filter((s) => s.revision?.element === element);
  if (inside.length > 0) return [inside[0]!.start, inside[inside.length - 1]!.end];
  const end = segs.length > 0 ? segs[segs.length - 1]!.end : 0;
  return [at ?? end, at ?? end];
}

// --- math (CR-002 section 51) ------------------------------------------------------------------

/** True for a value of the math model (`m:oMath`, `m:r`, `m:sSup`, ...). */
function isMathValue(value: unknown): boolean {
  const tn = (value as { TYPE_NAME?: unknown } | null | undefined)?.TYPE_NAME;
  return typeof tn === 'string' && tn.startsWith('org_docx4j_math.');
}

/** The text of an `m:t` (or a `w:t`) in an `m:r`; undefined for anything else. */
function mathTextOf(item: Element): string | undefined {
  if (item?.name?.localPart !== 't') return undefined;
  return String((item.value as { value?: unknown } | undefined)?.value ?? '');
}

const MATH_RUN_TRACK_CHANGE = 'org_docx4j_wml.CTMathRunTrackChange';

/**
 * The list a math run's revision is in now (docx4j `Resolver.listOf` and `currentOwner`, `28b5a4e91`): its `m:r`'s
 * content, or the `rest` of the `w:ins` or `w:del` around it (`m:r/w:ins/w:del`), or the `m:r`'s again once that
 * wrapper was kept; else `holder`, as it was listed.
 */
function mathOwner(holder: Element[], item: Element): Element[] {
  const parent = (item.value as { PARENT?: { TYPE_NAME?: string; content?: Element[]; rest?: Element[] } } | undefined)?.PARENT;
  const actual = parent?.TYPE_NAME === 'org_docx4j_math.CTR' ? parent.content : parent?.TYPE_NAME === MATH_RUN_TRACK_CHANGE ? parent.rest : undefined;
  return actual?.includes(item) ? actual : holder;
}

/**
 * The text of an `m:r`'s content, or of a `w:ins` or `w:del` in it, in a view: a wrapper's content counts where the
 * view keeps it, and one nested in another (`m:r/w:ins/w:del`) is read by its own kind, so neither view has that
 * text (docx4j `Trees.appendMathRunText`, `28b5a4e91`).
 */
function mathRunText(items: readonly Element[], view: 'accepted' | 'original'): string {
  let out = '';
  for (const item of items) {
    if ((item?.value as { TYPE_NAME?: string } | undefined)?.TYPE_NAME === MATH_RUN_TRACK_CHANGE) {
      if ((item.name.localPart === 'ins') === (view === 'accepted')) out += mathRunText(((item.value as wml.CTMathRunTrackChange).rest ?? []) as Element[], view);
      continue;
    }
    out += mathTextOf(item) ?? '';
  }
  return out;
}

/** Whether an `m:r`'s content, or a wrapper's in it, holds text, looking into its `w:ins` and `w:del` (docx4j `Trees.mathRunHasText`). */
function mathRunHasText(items: readonly Element[]): boolean {
  return items.some((item) => (item?.value as { TYPE_NAME?: string } | undefined)?.TYPE_NAME === MATH_RUN_TRACK_CHANGE
    ? mathRunHasText(((item.value as wml.CTMathRunTrackChange).rest ?? []) as Element[])
    : mathTextOf(item) !== undefined);
}

/**
 * A math run's revision resolved: `keep` (an insertion accepted, a deletion rejected) puts its content in
 * its place, in the `m:r` or in the wrapper it is nested in; otherwise it goes. Either way an `m:r` left with no
 * text, looking into its wrappers, goes, so an insertion accepted after the deletion nested in it was accepted
 * leaves nothing (docx4j's reading of Word's Accept All and Reject All of `tracked-changes-equations.docx`, and
 * `Resolver.mathRun` since `28b5a4e91`, CR-041).
 */
function resolveMathRun(t: Extract<TrackedChangeTarget, { kind: 'mathRun' }>, keep: boolean): void {
  const content = mathOwner(t.holder, t.item);
  const i = content.indexOf(t.item);
  if (i < 0) return;
  const runContent = (t.run.value.content ?? []) as Element[];
  if (keep) {
    const parent = content === runContent ? t.run.value : (t.item.value as { PARENT?: object }).PARENT ?? t.run.value;
    const moved = ((t.value.rest ?? []) as Element[]).splice(0);
    content.splice(i, 1, ...moved);
    linkParents(moved, parent);
  } else {
    discarding(t.item);
    content.splice(i, 1);
  }
  if (!mathRunHasText(runContent)) {
    const container = (t.run.value as { PARENT?: object }).PARENT;
    remove(t.runOwner, t.run as Element);
    dropEmptiedEquation(container);
  }
}

/**
 * A structure's insertion or deletion resolved: `keep` drops the marker, its recorded run properties
 * becoming the control's when it has none, as Word's saves have them; otherwise the structure goes
 * whole from its list. An argument's own marker has no structure, and is dropped either way.
 */
function resolveMathStructure(t: Extract<TrackedChangeTarget, { kind: 'mathStructure' }>, keep: boolean): void {
  const ctrlPr = t.ctrlPr;
  if (t.nestedIn) {
    // the w:del inside the m:ctrlPr's w:ins (docx4j c8c09a13d, round mathrev-w2): accepted, the structure goes, as
    // for any deletion; rejected, the insertion stays, its run properties the deletion's
    if (!keep && t.structure && t.owner) {
      const container = (t.structure.value as { PARENT?: object } | undefined)?.PARENT;
      remove(t.owner, t.structure);
      dropEmptiedEquation(container);
      return;
    }
    const del = t.nestedIn.del;
    if (del && !t.nestedIn.rPr && del.rPr) {
      t.nestedIn.rPr = del.rPr;
      linkParents(del.rPr, t.nestedIn);
    }
    delete t.nestedIn.del;
    return;
  }
  const nested = t.revision === 'ins' ? ctrlPr.ins?.del : undefined;
  if (nested && keep) {
    // an insertion holding another author's deletion, accepted: the deletion stays, now the structure's own
    delete ctrlPr.ins;
    ctrlPr.del = nested;
    (nested as { PARENT?: object }).PARENT = ctrlPr;
    return;
  }
  if (!keep && t.structure && t.owner) {
    const container = (t.structure.value as { PARENT?: object } | undefined)?.PARENT;
    remove(t.owner, t.structure);
    dropEmptiedEquation(container);
    return;
  }
  if (!ctrlPr.rPr && t.value.rPr) {
    ctrlPr.rPr = rPrFromElements(t.value.rPr.egrPrBase ?? []);
    linkParents(ctrlPr.rPr, ctrlPr);
  }
  if (t.revision === 'ins') delete ctrlPr.ins; else delete ctrlPr.del;
}

/**
 * An `m:oMath` that a resolution left with nothing in it goes, and an `m:oMathPara` left with none of its
 * `m:oMath` goes with it, as Word's Accept All of an equation deleted whole has it (check 57, CR-002 section
 * 62.2, F1; docx4j's `Resolver.mathRun` leaves them). A paragraph whose mark went with the equation is then
 * empty, or joined to the next one empty-handed. An argument left empty stays: its structure keeps its places.
 */
function dropEmptiedEquation(container: object | undefined): void {
  const equation = container as math.CTOMath | undefined;
  if (equation?.TYPE_NAME !== 'org_docx4j_math.CTOMath' || (equation.egoMathElements ?? []).length > 0) return;
  const holder = (equation as { PARENT?: object }).PARENT as math.CTOMathPara | undefined;
  if (holder?.TYPE_NAME === 'org_docx4j_math.CTOMathPara') {
    const i = holder.oMath.indexOf(equation);
    if (i >= 0) holder.oMath.splice(i, 1);
    if (holder.oMath.length === 0) removeValue(holder);
    return;
  }
  removeValue(equation);
}

/** A value's element taken from the list its `PARENT` keeps. */
function removeValue(value: object): void {
  const parent = (value as { PARENT?: object }).PARENT;
  const list = parent ? runItemsOf(parent) ?? childrenOf(parent) : undefined;
  const element = list?.find((e) => e === value || (e as { value?: unknown })?.value === value);
  if (list && element) remove(list, element);
}

/** What is above a math value as `mathTokens` walks down: the value, the element holding it and that element's list. */
interface MathLevel { value: object; item: unknown; owner: Element[] | undefined }

/** The equation a math piece is in: the outermost level's element, the one in the paragraph. */
function equationOf(stack: MathLevel[]): { equation?: Element } {
  const top = stack[0]?.item as Element | undefined;
  return top && typeof top === 'object' && 'name' in top ? { equation: top } : {};
}

/**
 * An equation's single changes, in document order, docx4j's walk (its CR-043 `Lister.math`): a
 * revision inside an `m:r`; a structure's, in its `m:ctrlPr`, which comes before the structure's
 * arguments; and a run-level revision holding math. A math run with text and no revision keeps the
 * pieces either side apart, as plain text does.
 */
function mathTokens(paragraph: Paragraph | undefined, value: object, item: unknown, owner: Element[] | undefined, stack: MathLevel[], out: TrackedChangeToken[]): void {
  const tn = (value as { TYPE_NAME?: string }).TYPE_NAME;
  if (tn === 'org_docx4j_math.CTR') {
    const content = ((value as math.CTR).content ?? []) as Element[];
    // a w:ins or w:del in the m:r, then what is nested in it: a revision inside a revision (Word's m:r/w:ins/w:del,
    // inserted math another author deleted, round mathrev-w1) listed apart, as a run's is (docx4j Lister.mathRunChange)
    const mathRunChange = (c: Element, holder: Element[], runOwner: Element[]): void => {
      const cv = c.value as wml.CTMathRunTrackChange;
      out.push(new TrackedChange({ kind: 'mathRun', revision: c.name.localPart === 'del' ? 'del' : 'ins', item: c, run: item as Element<math.CTR>, runOwner, holder, value: cv, ...equationOf(stack) }, paragraph));
      const rest = (cv.rest ?? []) as Element[];
      let nested = false;
      for (const n of rest) {
        if ((n?.value as { TYPE_NAME?: string } | undefined)?.TYPE_NAME !== MATH_RUN_TRACK_CHANGE) continue;
        if (!nested) out.push(BREAK);
        nested = true;
        mathRunChange(n, rest, runOwner);
      }
      if (nested) out.push(BREAK);
    };
    for (const c of content) {
      const cv = c?.value as { TYPE_NAME?: string } | undefined;
      if (cv?.TYPE_NAME === MATH_RUN_TRACK_CHANGE && owner) mathRunChange(c, content, owner);
      else if (mathTextOf(c) !== undefined) out.push(BREAK);
    }
    return;
  }
  if (tn === 'org_docx4j_math.CTCtrlPr') {
    const ctrlPr = value as math.CTCtrlPr;
    if (!ctrlPr.ins && !ctrlPr.del) return;
    // in m:sSupPr in m:sSup, the structure is two up; an argument's (m:e's) own marks none
    const parent = stack[stack.length - 1];
    const grand = parent && (parent.value as { TYPE_NAME?: string }).TYPE_NAME !== 'org_docx4j_math.CTOMathArg' ? stack[stack.length - 2] : undefined;
    const structure = { ...(grand?.owner ? { structure: grand.item as Element, owner: grand.owner } : {}), ...equationOf(stack) };
    if (ctrlPr.ins) out.push(new TrackedChange({ kind: 'mathStructure', revision: 'ins', ctrlPr, value: ctrlPr.ins, ...structure }, paragraph));
    if (ctrlPr.ins?.del) {
      // a w:del inside the w:ins (docx4j c8c09a13d, round mathrev-w2): its own change, kept apart from the insertion
      out.push(BREAK);
      out.push(new TrackedChange({ kind: 'mathStructure', revision: 'del', ctrlPr, value: ctrlPr.ins.del, nestedIn: ctrlPr.ins, ...structure }, paragraph));
      out.push(BREAK);
    }
    if (ctrlPr.del) out.push(new TrackedChange({ kind: 'mathStructure', revision: 'del', ctrlPr, value: ctrlPr.del, ...structure }, paragraph));
    return;
  }
  stack.push({ value, item, owner });
  for (const key of Object.keys(value)) {
    if (key === 'PARENT' || key === 'TYPE_NAME') continue;
    const field = (value as Record<string, unknown>)[key];
    if (typeof field !== 'object' || field === null) continue;
    if (Array.isArray(field)) {
      const list = field as Element[];
      for (const c of list) {
        if (typeof c !== 'object' || c === null) continue;
        const kind = revisionKindOf(c);
        if (kind !== undefined) {
          // a w:ins or w:del holding m:r: as runs (schema-legal; docx4j's U7, in no fixture)
          out.push(new TrackedChange({ kind: 'run', revision: kind, element: c, owner: list, value: c.value as wml.CTTrackChange }, paragraph));
          continue;
        }
        const cv = c !== null && typeof c === 'object' && 'value' in c && 'name' in c ? c.value : c;
        if (isMathValue(cv)) mathTokens(paragraph, cv as object, c, list, stack, out);
      }
    } else if (isMathValue(field)) mathTokens(paragraph, field, field, undefined, stack, out);
  }
  stack.pop();
}

// --- moves -------------------------------------------------------------------------------------

/**
 * One piece of a move's markup, in document order: a range marker, a run-level half (`w:moveFrom`
 * or `w:moveTo` around runs), or a moved paragraph's mark (`w:pPr/w:rPr/w:moveFrom` or `w:moveTo`).
 */
export type MovePiece =
  | { kind: 'start'; side: 'from' | 'to'; id: number; name: string; element: Element; owner: Element[] }
  | { kind: 'end'; side: 'from' | 'to'; id: number; element: Element; owner: Element[] }
  | { kind: 'half'; side: 'from' | 'to'; element: Element; owner: Element[]; names: string[] }
  | { kind: 'mark'; side: 'from' | 'to'; paragraph: Element<wml.P>; container: Element[]; names: string[] }
  /** Anything else directly in a paragraph while a range is open: text typed into moved text, say. */
  | { kind: 'inner'; side: 'from' | 'to'; element: Element; owner: Element[]; names: string[] };

const RANGE_MARKERS: Readonly<Record<string, { kind: 'start' | 'end'; side: 'from' | 'to' }>> = {
  moveFromRangeStart: { kind: 'start', side: 'from' }, moveFromRangeEnd: { kind: 'end', side: 'from' },
  moveToRangeStart: { kind: 'start', side: 'to' }, moveToRangeEnd: { kind: 'end', side: 'to' },
};

/**
 * Accepts or rejects the whole move a run-level half belongs to, as Word's Review tab does from
 * either half (`test/README.md` check 18, Word 16.0.20326.20158; Office JS cannot list a move at
 * all there, check 17). Word pairs the halves by the `w:name` on their range starts
 * (`w:moveFromRangeStart`, `w:moveToRangeStart`); `w:moveFrom` and `w:moveTo` carry none, so a half
 * belongs to the move whose range of its side is open where it stands. Accepting keeps the
 * destination and removes the source, paragraph mark and all; rejecting the other way round; the
 * four range markers go either way. Returns false for a half in no named range - markup without
 * range markers, or a half already resolved - which the caller then treats on its own, as before.
 */
function resolveMove(change: TrackedChange, action: 'accept' | 'reject'): boolean {
  const t = change.target;
  if (t.kind !== 'run' || !change.paragraph) return false;
  const story = storyOf(t.element.value as object);
  const pieces = movePiecesOf(story);
  const half = pieces.find((piece) => piece.kind === 'half' && piece.element === t.element);
  if (!half || half.kind !== 'half' || half.names.length === 0) return false;
  const name = half.names[0]!;
  const ids = new Set(pieces.filter((piece) => piece.kind === 'start' && piece.name === name).map((piece) => (piece as { id: number }).id));
  const mine = pieces.filter((piece) =>
    (piece.kind === 'start' && piece.name === name) || (piece.kind === 'end' && ids.has(piece.id))
    || ((piece.kind === 'half' || piece.kind === 'mark' || piece.kind === 'inner') && piece.names.includes(name)));
  // A destination whose source is gone is kept whichever way it is resolved: Word rejected such a
  // move and left its text, plain, where it stood (test/README.md check 20 case 12).
  const orphan = !mine.some((piece) => piece.side === 'from');
  const kept = action === 'accept' || orphan ? 'to' : 'from';
  const broken = orphan || !mine.some((piece) => piece.side === 'to');

  // the markers first: a range end between two paragraphs would stop the paragraph join below
  for (const piece of mine) if (piece.kind === 'start' || piece.kind === 'end') remove(piece.owner, piece.element);
  // Rejected, a move takes with it everything typed into its destination: Word's default when moved
  // text was edited (the Tracked Moves Conflict Dialog's "keep original location text", check 20
  // cases 01 and 04). Text typed before the range starts is outside the move and stays (case 03).
  // What accepting does to text typed into the source was not measured, so it is left alone.
  if (kept === 'from') {
    for (const piece of mine) if (piece.kind === 'inner' && piece.side === 'to') remove(piece.owner, piece.element);
  }
  for (const piece of mine) {
    if (piece.kind !== 'half') continue;
    const target = { kind: 'run' as const, revision: piece.side === 'from' ? 'moveFrom' as const : 'moveTo' as const, element: piece.element, owner: piece.owner, value: piece.element.value as wml.CTTrackChange };
    if (piece.side === kept) { if (piece.side === 'from') restoreDeleted(target); else unwrap(target); }
    else remove(piece.owner, piece.element);
  }
  // the paragraph marks last, last first, so that a join never disturbs one still to do
  const marks = mine.filter((piece): piece is Extract<MovePiece, { kind: 'mark' }> => piece.kind === 'mark');
  for (let i = marks.length - 1; i >= 0; i--) {
    const mark = marks[i]!;
    const p = mark.paragraph.value;
    if (mark.side === kept) {
      const rPr = p.pPr?.rPr;
      if (rPr) delete rPr[mark.side === 'from' ? 'moveFrom' : 'moveTo'];
      pruneParagraphProperties(p);
    } else if ((p.content ?? []).length === 0) {
      remove(mark.container, mark.paragraph as Element);                 // the moved paragraph, emptied: gone, as in Word
    } else {
      const rPr = p.pPr?.rPr;
      if (rPr) delete rPr[mark.side === 'from' ? 'moveFrom' : 'moveTo'];
      joinWithNext({ container: mark.container, element: mark.paragraph, p });
    }
  }
  if (broken) dissolveBrokenMoves(story);
  return true;
}

/**
 * The story a paragraph is in, for its moves: the outermost array of block content above it (a body, a
 * header, a note). A kept `mc:AlternateContent`'s selected branch is part of the story it stands in, as
 * Word reads it; another branch is a story of its own, its list (docx4j's twin stories, its CR-051 phase
 * 2; CR-013 phase 3), so a move is paired within the branch. `value` may be the paragraph or anything in
 * it, a run-level branch's revision among them.
 */
export function storyOf(value: object): Element[] {
  let story: Element[] | undefined;
  for (let o: object | undefined = value; o !== undefined; o = (o as { PARENT?: object }).PARENT) {
    const tn = (o as { TYPE_NAME?: string }).TYPE_NAME;
    if (tn !== undefined && BRANCH_TYPES.has(tn)) {
      const ac = (o as { PARENT?: object }).PARENT as mce.AlternateContent | undefined;
      const items = (o as { any?: Element[] }).any;
      if (ac && items && selectedBranchOf(ac) !== items) return items;
      continue;
    }
    const content = (o as { content?: unknown }).content;
    if (Array.isArray(content) && tn !== 'org_docx4j_wml.P') story = content as Element[];
  }
  return story ?? [];
}

/** Every piece of move markup in a story, in document order, each half and mark with the names of the ranges open over it. */
export function movePiecesOf(story: Element[]): MovePiece[] {
  const out: MovePiece[] = [];
  const open = { from: new Map<number, string>(), to: new Map<number, string>() };
  const visit = (items: Element[], runLevel = false): void => {
    for (const el of items) {
      const marker = RANGE_MARKERS[el.name?.localPart ?? ''];
      const value = el.value as { id?: number; name?: string } | undefined;
      if (marker && value) {
        const id = Number(value.id);
        if (marker.kind === 'start') { open[marker.side].set(id, value.name ?? ''); out.push({ kind: 'start', side: marker.side, id, name: value.name ?? '', element: el, owner: items }); }
        else { open[marker.side].delete(id); out.push({ kind: 'end', side: marker.side, id, element: el, owner: items }); }
        continue;
      }
      const revision = revisionKindOf(el);
      if (revision === 'moveFrom' || revision === 'moveTo') {
        const side = revision === 'moveFrom' ? 'from' : 'to';
        out.push({ kind: 'half', side, element: el, owner: items, names: [...open[side].values()] });
      } else if (runLevel) {
        for (const side of ['from', 'to'] as const) {
          if (open[side].size > 0) out.push({ kind: 'inner', side, element: el, owner: items, names: [...open[side].values()] });
        }
      }
      const v = el.value;
      if (typeof v !== 'object' || v === null) continue;
      // a kept mc:AlternateContent at block, row or cell level: its selected branch, part of this story
      // (`storyOf`); among runs it is one object, as before (CR-010 phase 3)
      if (typeNameOf(el) === ALTERNATE_CONTENT) { if (!runLevel) visit(selectedBranchOf(v as mce.AlternateContent) ?? []); continue; }
      const children = childrenOf(v) ?? runItemsOf(v);
      if (children) visit(children, typeNameOf(el) === 'org_docx4j_wml.P');
      if (typeNameOf(el) === 'org_docx4j_wml.P') {
        const rPr = (v as wml.P).pPr?.rPr;
        for (const side of ['from', 'to'] as const) {
          if (rPr?.[side === 'from' ? 'moveFrom' : 'moveTo']) {
            out.push({ kind: 'mark', side, paragraph: el as Element<wml.P>, container: items, names: [...open[side].values()] });
          }
        }
      }
    }
  };
  visit(story);
  return out;
}

/**
 * A move half in no named range - its range markers gone - resolved as Word resolved one (check 20
 * cases 13 and 14, where Word showed it as an insertion or a deletion): a `w:moveTo` as an insertion,
 * a `w:moveFrom` as a deletion, its paragraph mark with it, so that a paragraph whose text and mark
 * both go goes whole. Then the rest of the broken pair is dissolved (`dissolveBrokenMoves`).
 */
function resolveRangelessHalf(change: TrackedChange, action: 'accept' | 'reject'): boolean {
  const t = change.target;
  const paragraph = change.paragraph;
  if (t.kind !== 'run' || (t.revision !== 'moveTo' && t.revision !== 'moveFrom') || !paragraph) return false;
  const story = storyOf(t.element.value as object);
  const pieces = movePiecesOf(story);
  const half = pieces.find((piece) => piece.kind === 'half' && piece.element === t.element);
  if (!half || half.kind !== 'half' || half.names.length > 0) return false;

  const side = half.side;
  const key = side === 'from' ? 'moveFrom' : 'moveTo';
  const keep = (side === 'to') === (action === 'accept');     // an insertion accepted, a deletion rejected
  if (!keep) remove(t.owner, t.element);
  else if (side === 'to') unwrap(t);
  else restoreDeleted(t);
  const mark = pieces.find((piece) => piece.kind === 'mark' && piece.side === side && piece.paragraph === paragraph.element && piece.names.length === 0);
  const p = paragraph.p;
  if (mark && p.pPr?.rPr?.[key]) {
    if (keep) {
      delete p.pPr.rPr[key];
      pruneParagraphProperties(p);
    } else if ((p.content ?? []).length === 0) {
      remove(paragraph.container, paragraph.element);
    } else {
      delete p.pPr.rPr[key];
      joinWithNext(paragraph);
    }
  }
  dissolveBrokenMoves(story);
  return true;
}

/**
 * Every move half and moved paragraph mark in the story that cannot be paired - in no named range,
 * or in one whose `w:name` no range of the other side carries - turned into the plain `w:ins` or
 * `w:del` it stands for, pending, its range markers kept. That is how Word saved each broken pair
 * in check 20 (re-run, cases 12 to 14, saved unchanged) and what it left of the other side once one
 * was accepted or rejected. It runs after a broken move is resolved, and only then, so a document's
 * other moves are left as they are; but a broken pair's halves cannot be told from another's, so
 * this takes them all.
 */
function dissolveBrokenMoves(story: Element[]): void {
  const pieces = movePiecesOf(story);
  const named = { from: new Set<string>(), to: new Set<string>() };
  for (const piece of pieces) if (piece.kind === 'start') named[piece.side].add(piece.name);
  const unpaired = (side: 'from' | 'to', names: string[]): boolean => {
    const other = named[side === 'from' ? 'to' : 'from'];
    return names.every((name) => !other.has(name));          // true for no names too
  };
  for (const piece of pieces) {
    if (piece.kind === 'half' && unpaired(piece.side, piece.names)) toPlainRevision(piece.element, piece.owner, piece.side === 'from' ? 'del' : 'ins');
    if (piece.kind === 'mark' && unpaired(piece.side, piece.names)) {
      const rPr = piece.paragraph.value.pPr?.rPr;
      if (piece.side === 'from' && rPr?.moveFrom) { rPr.del = rPr.moveFrom; delete rPr.moveFrom; }
      if (piece.side === 'to' && rPr?.moveTo) { rPr.ins = rPr.moveTo; delete rPr.moveTo; }
    }
  }
}

/**
 * A `w:moveFrom` turned into the plain `w:del` of the same runs, their text become deleted text, or a
 * `w:moveTo` into the plain `w:ins`.
 */
function toPlainRevision(element: Element, owner: Element[], kind: 'ins' | 'del'): void {
  const value = element.value as unknown as wml.CTTrackChange;
  const items = runItemsOf(element.value as object) ?? [];
  if (kind === 'del') for (const item of items) if (typeNameOf(item) === 'org_docx4j_wml.R') toDeletedText(item.value as wml.R);
  const plain = {
    name: { namespaceURI: W_NS, localPart: kind },
    value: { TYPE_NAME: kind === 'del' ? 'org_docx4j_wml.RunDel' : 'org_docx4j_wml.RunIns', id: value.id, author: value.author, date: value.date, customXmlOrSmartTagOrSdt: items },
  } as unknown as Element;
  const i = owner.indexOf(element);
  if (i < 0) return;
  owner.splice(i, 1, plain);
  linkParents(items, plain.value as object);
  linkParents(plain, (value as { PARENT?: object }).PARENT);
}

// --- collecting ----------------------------------------------------------------------------

/**
 * The tracked changes of one paragraph, in document order, touching pieces grouped as Office JS
 * groups them (`groupTouching`). Office JS lists the changes that start in the paragraph (check 22):
 * pieces that carry on a change from the paragraph before - its inserted or deleted mark - are left
 * to that paragraph, and a change running on into the next is cut at this paragraph's end.
 */
export function trackedChangesOfParagraph(paragraph: Paragraph): TrackedChange[] {
  const tokens = trackedChangeTokensOfParagraph(paragraph);
  const before = markBefore(paragraph);
  if (before) {
    for (let i = 0; i < tokens.length;) {
      const token = tokens[i]!;
      if (token === BREAK) break;
      const kind = groupable(token);
      if (kind === undefined) { i++; continue; }
      if (kind !== before.kind || token.author !== before.author) break;
      tokens.splice(i, 1);
    }
  }
  return groupTouching(tokens);
}

/** The last revision on the mark of the paragraph before this one in its container, if any. */
function markBefore(paragraph: Paragraph): { kind: 'ins' | 'del' | 'format'; author: string } | undefined {
  const i = paragraph.container.indexOf(paragraph.element);
  const previous = i > 0 ? paragraph.container[i - 1] : undefined;
  if (!previous || typeNameOf(previous) !== 'org_docx4j_wml.P') return undefined;
  const rPr = (previous.value as wml.P).pPr?.rPr;
  if (rPr?.del) return { kind: 'del', author: rPr.del.author };
  if (rPr?.ins) return { kind: 'ins', author: rPr.ins.author };
  if (rPr?.rPrChange) return { kind: 'format', author: rPr.rPrChange.author };
  return undefined;
}

/** Between two tracked changes: something unrevised - text, a paragraph mark, a table - that keeps them apart. */
export const BREAK = 'break' as const;
export type TrackedChangeToken = TrackedChange | typeof BREAK;

/**
 * How a listing takes the branches of a kept `mc:AlternateContent` (CR-013 phase 3), docx4j's two
 * `Lister`s: `'listed'`, the public listing, lists the selected branch's changes where the element stands
 * and pairs each other branch's with them as twins (`pairTwins`), so that resolving a listed change
 * resolves its twins; `'every'`, resolve-all's, lists every other branch's changes on their own, into
 * `extra`, which the caller puts after the story's, so that each is resolved, matched by a filter on its
 * own, and the selected branch's grouping is the public listing's.
 */
export interface Listing {
  mode: 'listed' | 'every';
  extra: TrackedChangeToken[];
  /**
   * For `ResolvedView`, which plans a resolution without making it: list too the changes that show only once an inserted
   * field is accepted (true) or rejected (false), which resolve-all finds by listing again. Undefined for everyone else: the
   * field is one change, whatever is in it (CR-012 section 36.11; docx4j's `Lister`, its CR-046 section 14).
   */
  after?: boolean;
}

/** The public listing's (`Listing`). */
export function listedListing(): Listing {
  return { mode: 'listed', extra: [] };
}

/** The changes in the other branches each listed change resolves too (`TrackedChange.resolveTwins`). */
const twinsOf = new WeakMap<TrackedChange, TrackedChange[]>();

/**
 * A kept `mc:AlternateContent`'s changes: its selected branch's into `into`, as Word reads them, keeping
 * nothing apart (CR-013 phase 2); each other branch's paired with them as twins or, resolve-all's,
 * listed on their own after the story's (`Listing`). `visit` lists one branch's items, at the element's
 * level (blocks, rows, cells or runs).
 */
export function alternateTokens(ac: mce.AlternateContent, visit: (items: Element[], into: TrackedChangeToken[]) => void, into: TrackedChangeToken[], listing: Listing): void {
  const read = selectedBranchOf(ac);
  const primary: TrackedChangeToken[] = [];
  visit(read ?? [], primary);
  into.push(...primary);
  for (const branch of branchesOf(ac)) {
    if (branch === read) continue;
    const tokens: TrackedChangeToken[] = [];
    visit(branch, tokens);
    if (listing.mode === 'every') listing.extra.push(BREAK, ...tokens, BREAK);
    else pairTwins(primary, tokens);
  }
}

/**
 * Another branch's changes attached to the listed branch's as twins, piece by piece: the n-th single
 * change of a kind with the n-th of that kind, never by id, as docx4j pairs a text box's `mc:Fallback`
 * changes and a branch's (its `Lister.pairTwins`; Word gives twins different ids). docx4j pairs the
 * listed changes, groups included; pieces are paired here, since this listing groups the selected
 * branch's with what touches the element, so a piece resolved on its own resolves its twin too.
 */
export function pairTwins(primary: readonly TrackedChangeToken[], twins: readonly TrackedChangeToken[]): void {
  const piecesOf = (tokens: readonly TrackedChangeToken[]): TrackedChange[] => tokens.flatMap((token) => (token === BREAK ? [] : token.pieces));
  const byKind = new Map<TrackedChangeKind, TrackedChange[]>();
  for (const twin of piecesOf(twins)) {
    let list = byKind.get(twin.kind);
    if (!list) byKind.set(twin.kind, list = []);
    list.push(twin);
  }
  const seen = new Map<TrackedChangeKind, number>();
  for (const piece of piecesOf(primary)) {
    const n = seen.get(piece.kind) ?? 0;
    seen.set(piece.kind, n + 1);
    const twin = byKind.get(piece.kind)?.[n];
    if (!twin) continue;
    let list = twinsOf.get(piece);
    if (!list) twinsOf.set(piece, list = []);
    list.push(twin);
  }
}

/**
 * A paragraph's single changes in document order, its mark last, with a `BREAK` wherever unrevised
 * content stands between two of them: `groupTouching` makes the groups from these.
 */
export function trackedChangeTokensOfParagraph(paragraph: Paragraph, listing: Listing = listedListing()): TrackedChangeToken[] {
  const out: TrackedChangeToken[] = [];
  const p = paragraph.p;
  const pPrChange = p.pPr?.pPrChange;
  if (pPrChange) out.push(new TrackedChange({ kind: 'paragraphProperties', value: pPrChange }, paragraph));
  tokensOfRunLevel(paragraph, (p.content ?? []) as Element[], out, listing);
  const rPr = p.pPr?.rPr;
  // a mark whose formatting changed is a piece, grouping with its runs' (check 27: "Before.\r")
  if (rPr?.rPrChange) out.push(new TrackedChange({ kind: 'markProperties', value: rPr.rPrChange }, paragraph));
  if (rPr?.ins) out.push(new TrackedChange({ kind: 'mark', mark: 'ins', value: rPr.ins }, paragraph));
  if (rPr?.del) out.push(new TrackedChange({ kind: 'mark', mark: 'del', value: rPr.del }, paragraph));
  if (!rPr?.ins && !rPr?.del && !rPr?.rPrChange) out.push(BREAK);
  const sectPr = p.pPr?.sectPr;
  if (sectPr?.sectPrChange) {
    out.push(new TrackedChange({ kind: 'sectionProperties', sectPr, value: sectPr.sectPrChange, text: `${sectionText(paragraph.container, paragraph.container.indexOf(paragraph.element) + 1)}\f` }, paragraph));
  }
  return out;
}

/**
 * The text of the section that ends at `end` (exclusive) in a container: its paragraphs' text, a `\r`
 * between them, back to the previous section break.
 */
function sectionText(items: Element[], end: number): string {
  let from = end - 1;
  while (from > 0 && !(typeNameOf(items[from - 1]!) === 'org_docx4j_wml.P' && (items[from - 1]!.value as wml.P).pPr?.sectPr)) from--;
  return items.slice(Math.max(from, 0), end).filter((el) => typeNameOf(el) === 'org_docx4j_wml.P')
    .map((el) => textOfView(el.value as object, { view: 'accepted', characters: 'textOf' })).join('\r');
}

/**
 * The changes that show once the inserted field at `i` is resolved, for a listing with `after`. Accepted, its `w:ins` pieces are
 * unwrapped: a deletion inside one, and an equation in its result, are changes of their own. Rejected, its insertions and runs
 * are gone, and an equation among them stays. Listed over the list as the resolution leaves it. docx4j `Lister.leftOfField`.
 */
function leftOfField(paragraph: Paragraph, items: Element[], i: number, span: readonly Element[], out: TrackedChangeToken[], listing: Listing): void {
  const left: Element[] = [];
  for (const el of span) {
    if (revisionKindOf(el) === 'ins') { if (listing.after) left.push(...runItemsOf(el.value as object) ?? []); }
    else if (listing.after || typeNameOf(el) !== 'org_docx4j_wml.R') left.push(el);
  }
  // plain runs, most fields' whole content, have none
  if (left.every((el) => typeNameOf(el) === 'org_docx4j_wml.R' && !(el.value as wml.R).rPr?.rPrChange)) return;
  tokensOfRunLevel(paragraph, [...items.slice(0, i), ...left, ...items.slice(i + span.length)], out, listing, i, i + left.length);
}

function tokensOfRunLevel(paragraph: Paragraph, items: Element[], out: TrackedChangeToken[], listing: Listing, from = 0, to = items.length): void {
  for (let i = from; i < to; i++) {
    const el = items[i]!;
    if (el.value === undefined) continue; // a DOM element a branch's wildcard keeps: no change in it to list (CR-026 section 4.8)
    // an inline control or custom XML element that is itself an insertion: a piece, then what is in it
    const inserted = holderChangeAt(items, i, paragraph);
    if (inserted) {
      out.push(inserted);
      tokensOfRunLevel(paragraph, childrenOf(items[i + 1]!.value as object) ?? [], out, listing);
      i += 2;
      continue;
    }
    // a field Word inserted, its separator and result plain between two insertions: one piece
    const field = insertedFieldAt(items, i, paragraph);
    if (field && field.target.kind === 'field') {
      out.push(field);
      if (listing.after !== undefined) leftOfField(paragraph, items, i, field.target.span, out, listing);
      i += field.target.span.length - 1;
      continue;
    }
    // an equation: the revisions in its runs and on its structures (section 51)
    if (isMathValue(el.value)) {
      mathTokens(paragraph, el.value as object, el, items, [], out);
      continue;
    }
    const kind = revisionKindOf(el);
    if (kind !== undefined) {
      // moved text is content Office JS cannot list (checks 16, 17), and is kept apart
      const move = kind === 'moveFrom' || kind === 'moveTo';
      if (move) out.push(BREAK);
      out.push(new TrackedChange({ kind: 'run', revision: kind, element: el, owner: items, value: el.value as wml.CTTrackChange }, paragraph));
      if (move) out.push(BREAK);
      const nested = runItemsOf(el.value as object);
      if (nested) {
        // a revision inside a revision (a deletion of inserted text) was not measured: listed apart
        const inner: TrackedChangeToken[] = [];
        tokensOfRunLevel(paragraph, nested, inner, listing);
        if (inner.some((token) => token !== BREAK && token.target.kind === 'run')) out.push(BREAK, ...inner, BREAK);
        else out.push(...inner.filter((token) => token !== BREAK));
      }
      continue;
    }
    if (typeNameOf(el) === 'org_docx4j_wml.R') {
      // a run whose formatting changed is a piece of its own; one that did not keeps pieces apart -
      // if it has text: a run holding only a comment reference does not (check 32: one author's two
      // w:ins with the reference run between them listed as one change)
      const run = el.value as wml.R;
      if (run.rPr?.rPrChange) out.push(new TrackedChange({ kind: 'runProperties', run, value: run.rPr.rPrChange }, paragraph));
      else if ((run.content ?? []).some((item) => itemTextOf(item as Element) !== undefined)) out.push(BREAK);
      continue;
    }
    // a kept mc:AlternateContent among runs: its selected branch, as Word reads it, keeping nothing apart
    // (CR-013 phase 2; docx4j CR-051 section 10.5 item 3), the other branches' changes its twins (phase 3)
    if (typeNameOf(el) === ALTERNATE_CONTENT) {
      alternateTokens(el.value as mce.AlternateContent, (branch, into) => tokensOfRunLevel(paragraph, branch, into, listing), out, listing);
      continue;
    }
    // a run holder that is not itself an insertion - a hyperlink, a field, a control or custom XML
    // element that was there - keeps the insertions inside it apart from those outside: Office JS
    // listed "before ", "link" and " after" as three changes over a w:ins in a w:hyperlink, and the same
    // over a w:fldSimple and an unmarked inline w:sdt (check 30, part C), against one change over an
    // inserted control (above) and over Word's own one-w:ins forms
    const nested = runItemsOf(el.value as object);
    if (nested) { out.push(BREAK); tokensOfRunLevel(paragraph, nested, out, listing); out.push(BREAK); }
  }
}

/**
 * What a piece groups as: a `w:ins` or `w:del` around runs, or an inserted or deleted mark; a run's
 * `w:rPrChange` (check 28: bold on an italic run and a plain one, one change). Moves and a
 * paragraph's `w:pPrChange` do not group.
 */
function groupable(change: TrackedChange): 'ins' | 'del' | 'format' | undefined {
  const t = change.target;
  if (t.kind === 'mark') return t.mark;
  if (t.kind === 'run' && (t.revision === 'ins' || t.revision === 'del')) return t.revision;
  if (t.kind === 'runProperties' || t.kind === 'markProperties') return 'format';
  if (t.kind === 'holder') return t.revision;
  if (t.kind === 'field') return 'ins';
  if (t.kind === 'mathRun' || t.kind === 'mathStructure') return t.revision;
  // an inserted or deleted row groups with rows and text touching it: Office JS lists an inserted
  // table of three rows, with the inserted paragraphs before and after it, as one change, and rows
  // added to a table that was there as one change per touching run of them (check 31)
  if (t.kind === 'row') return t.row;
  return undefined;
}

/**
 * Tokens made into the changes Office JS lists: consecutive pieces of one kind (inserted, deleted, or
 * a run's formatting) by one author, nothing unrevised between them, are one change (checks 22, 23
 * and 28: text and marks alike, dates regardless, formatting whatever it recorded; another author, or
 * one kind against another, starts a new one). A change that does not group - a paragraph's
 * properties, a move - is listed where it stands and does not break a group. A group of one piece is
 * that piece.
 */
export function groupTouching(tokens: TrackedChangeToken[]): TrackedChange[] {
  const out: (TrackedChange | TrackedChange[])[] = [];
  let open: TrackedChange[] | undefined;
  for (const token of tokens) {
    if (token === BREAK) { open = undefined; continue; }
    const kind = groupable(token);
    if (kind === undefined) { out.push(token); continue; }
    const last = open?.[open.length - 1];
    if (open && last && groupable(last) === kind && last.author === token.author) { open.push(token); continue; }
    open = [token];
    out.push(open);
  }
  return out.map((item) => {
    if (!Array.isArray(item)) return item;
    const first = item[0]!;
    if (item.length === 1) return first;
    return new TrackedChange({ kind: 'group', revision: groupable(first)!, pieces: item, value: first.target.value as wml.CTTrackChange }, first.paragraph, first.body);
  });
}

/**
 * The `w:trPr/w:ins` and `w:trPr/w:del` revisions of a table row. `inner` is the revision markup
 * of the row's own cells, which the row's change owns rather than reporting separately.
 */
export function trackedChangesOfRow(tr: Element<wml.Tr>, owner: Element[], inner: TrackedChange[] = [], table?: Located<wml.Tbl>, body?: Body): TrackedChange[] {
  const trPr = tr.value.trPr;
  const out: TrackedChange[] = [];
  if (trPr?.ins) out.push(new TrackedChange({ kind: 'row', row: 'ins', tr, owner, value: trPr.ins, inner, table }, undefined, body));
  if (trPr?.del) out.push(new TrackedChange({ kind: 'row', row: 'del', tr, owner, value: trPr.del, inner, table }, undefined, body));
  return out;
}

// --- CR-002 section 35: tables, cells, marks and sections --------------------------------------------

/** The change a table's property records make, one per table, or undefined when they make none. */
export function tablePropertiesChangeOf(tbl: Element<wml.Tbl>, body?: Body): TrackedChange | undefined {
  const records = tableRecordsOf(tbl.value);
  return records ? new TrackedChange({ kind: 'tableProperties', tbl, value: records.value }, undefined, body) : undefined;
}

/** A cell's own revision, `w:cellIns` or `w:cellDel`, or undefined. */
export function cellChangeOf(tc: Element<wml.Tc>, owner: Element[], tr: wml.Tr, body?: Body): TrackedChange | undefined {
  const tcPr = tc.value.tcPr;
  if (tcPr?.cellIns) return new TrackedChange({ kind: 'cell', cell: 'ins', tc, owner, tr, value: tcPr.cellIns }, undefined, body);
  if (tcPr?.cellDel) return new TrackedChange({ kind: 'cell', cell: 'del', tc, owner, tr, value: tcPr.cellDel }, undefined, body);
  return undefined;
}

/** The change to the body's last section (`w:body/w:sectPr/w:sectPrChange`), its text the section's paragraphs'. */
export function bodySectionChangeOf(container: { content?: Element[]; sectPr?: wml.SectPr }, body?: Body): TrackedChange | undefined {
  const sectPr = container.sectPr;
  if (!sectPr?.sectPrChange) return undefined;
  const items = container.content ?? [];
  return new TrackedChange({ kind: 'sectionProperties', sectPr, value: sectPr.sectPrChange, text: sectionText(items, items.length) }, undefined, body);
}

/**
 * A cell taken out of its row, the cell before it (else after it) widened over its grid columns, as
 * Word did rejecting an inserted cell and accepting a deleted one (check 27: `w:gridSpan` 2 and the
 * two widths added). The neighbour is the row's as a reader sees it, through cell-level controls and a
 * kept `mc:AlternateContent`'s selected branch; a cell in another branch (a twin) has its own branch's
 * cells for neighbours, and one alone there widens none, the row's neighbour having been widened once
 * when the selected branch's cell went, every branch spanning the same columns (CR-013 phase 3, docx4j's
 * `Tables.removeCell`, its 60bd4b9ad and 901a922a3).
 */
function removeCell(tc: Element<wml.Tc>, owner: Element[], tr: wml.Tr): void {
  const list = currentOwner(owner, tc as Element);
  const i = list.indexOf(tc);
  if (i < 0) return;
  let cells = cellsOf(tr, 'read').map((cell) => cell.element);
  if (!cells.includes(tc)) cells = list.filter((el) => typeNameOf(el) === 'org_docx4j_wml.Tc') as Element<wml.Tc>[];
  const at = cells.indexOf(tc);
  const neighbour = cells[at - 1] ?? cells[at + 1];
  discarding(tc);
  list.splice(i, 1);
  if (!neighbour) return;
  const removed = tc.value.tcPr;
  const kept = (neighbour.value.tcPr ??= { TYPE_NAME: 'org_docx4j_wml.TcPr' } as wml.TcPr);
  const span = (tcPr: wml.TcPrInner | undefined): number => Number(tcPr?.gridSpan?.val ?? 1) || 1;
  kept.gridSpan = { ...(kept.gridSpan ?? {}), val: span(kept) + span(removed) } as wml.TcPrInner.GridSpan;
  if (kept.tcW?.type === 'dxa' && removed?.tcW?.type === 'dxa') {
    kept.tcW = { ...kept.tcW, w: Number(kept.tcW.w ?? 0) + Number(removed.tcW.w ?? 0) } as wml.TblWidth;
  }
  linkParents(kept, neighbour.value);
}

/** A mark's formatting put back as its `w:rPrChange` recorded it, its own revisions (inserted, deleted, moved) kept. */
function restoreMarkProperties(p: wml.P, change: wml.ParaRPrChange): void {
  const rPr = p.pPr?.rPr;
  if (!rPr) return;
  const restored = restoredMark(rPr, change) as unknown as Record<string, unknown>;
  const target = rPr as unknown as Record<string, unknown>;
  for (const key of Object.keys(target)) if (key !== 'TYPE_NAME' && key !== 'PARENT') delete target[key];
  for (const [key, value] of Object.entries(restored)) if (key !== 'TYPE_NAME') target[key] = value;
  if (p.pPr) linkParents(rPr, p.pPr);
  pruneParagraphProperties(p);
}

/** What `restoreMarkProperties` puts in place of `current`, which it leaves as it is. docx4j `Props.restoredMark`. */
function restoredMark(current: wml.ParaRPr, change: wml.ParaRPrChange): wml.ParaRPr {
  const restored = { ...rPrFromElements(change.rPr?.egrPrBase ?? []), TYPE_NAME: 'org_docx4j_wml.ParaRPr' } as unknown as Record<string, unknown>;
  delete restored['PARENT'];
  for (const key of ['ins', 'del', 'moveFrom', 'moveTo'] as const) if (current[key] !== undefined) restored[key] = current[key];
  return restored as unknown as wml.ParaRPr;
}

/**
 * A section's properties put back as its `w:sectPrChange` recorded them. Word records only what
 * changed, and rejecting laid those over the section, the rest left as it stood (check 18's saved
 * file: the margins came back, the page size and columns stayed); a recorded `w:docGrid` of pitch 0
 * stands for none, and Word wrote none (check 18, and check 27's section break).
 */
function restoreSection(sectPr: wml.SectPr, change: wml.CTSectPrChange): void {
  const target = sectPr as unknown as Record<string, unknown>;
  for (const [key, value] of Object.entries(change.sectPr ?? {})) {
    if (key !== 'TYPE_NAME' && key !== 'PARENT') target[key] = deepCopy(value);
  }
  const grid = sectPr.docGrid as { linePitch?: unknown; type?: unknown; charSpace?: unknown } | undefined;
  if (grid && Number(grid.linePitch ?? 0) === 0 && grid.type === undefined && grid.charSpace === undefined) delete sectPr.docGrid;
  delete sectPr.sectPrChange;
  linkParents(sectPr, (sectPr as { PARENT?: object }).PARENT);
}

/**
 * What `acceptAll` and `rejectAll` resolve that is never listed: a `w:cellMerge`, which Office JS
 * cannot list (check 27: `getTrackedChanges` throws); a `w:numberingChange`, which Word no longer
 * writes and drops when one is put in, and whose record is the old number's text, so that a reject
 * too can only drop it; and a table's records that change nothing. A merge rejected gets the merge it
 * recorded back (docx4j's reading; unmeasured). A `w:customXmlInsRangeStart` or `End` left without
 * the form `holderChangeAt` lists marks nothing that can be found, and goes either way. Every branch
 * of a kept `mc:AlternateContent` at block, row and cell level is swept (CR-013 phase 3).
 */
export function resolveUnlisted(items: Element[], what: 'accept' | 'reject'): void {
  const visit = (list: Element[] | undefined): void => {
    if (!list) return;
    for (let i = list.length - 1; i >= 0; i--) {
      const name = list[i]!.name?.localPart;
      if (HOLDER_MARKERS.has(name ?? '')) list.splice(i, 1);
    }
    for (const el of list) {
      const tn = typeNameOf(el);
      if (tn === 'org_docx4j_wml.P') {
        const numPr = (el.value as wml.P).pPr?.numPr;
        if (numPr?.numberingChange) delete numPr.numberingChange;
        sweepMarkers((el.value as wml.P).content as Element[] | undefined);
        continue;
      }
      if (tn === 'org_docx4j_wml.Tbl') {
        const tbl = el.value as wml.Tbl;
        if (hasTableRecords(tbl) && !tableRecordsOf(tbl)) acceptTable(tbl);
        for (const row of rowsOf(tbl, 'every')) {
          for (const cell of cellsOf(row.element.value, 'every')) {
            const tcPr = cell.element.value.tcPr;
            if (tcPr?.cellMerge) resolveCellMerge(tcPr, what);
            visit(childrenOf(cell.element.value));
          }
        }
        continue;
      }
      const v = el.value;
      if (typeof v !== 'object' || v === null) continue;
      // every branch of a kept mc:AlternateContent (CR-013 phase 3)
      if (tn === ALTERNATE_CONTENT) for (const branch of branchesOf(v as mce.AlternateContent)) visit(branch);
      else visit(childrenOf(v));
    }
  };
  visit(items);
}

/** A holder's insertion and deletion markers: one left without the form `holderChangeAt` lists goes either way. */
const HOLDER_MARKERS = new Set(['customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd']);

/** Stray `w:customXmlInsRangeStart` / `End` markers (or `Del`) taken out of run-level content, through its holders and revisions. */
function sweepMarkers(items: Element[] | undefined): void {
  if (!items) return;
  for (let i = items.length - 1; i >= 0; i--) {
    const name = items[i]!.name?.localPart;
    if (HOLDER_MARKERS.has(name ?? '')) { items.splice(i, 1); continue; }
    const v = items[i]!.value;
    if (typeof v !== 'object' || v === null) continue;
    if (typeNameOf(items[i]!) === ALTERNATE_CONTENT) for (const branch of branchesOf(v as mce.AlternateContent)) sweepMarkers(branch);
    else sweepMarkers(runItemsOf(v));
  }
}

function resolveCellMerge(tcPr: wml.TcPr, what: 'accept' | 'reject'): void {
  const change = tcPr.cellMerge!;
  delete tcPr.cellMerge;
  if (what === 'accept') return;
  const orig = (change as { vMergeOrig?: string }).vMergeOrig;
  if (orig === 'rest') tcPr.vMerge = { val: 'restart' } as wml.TcPrInner.VMerge;
  else if (orig === 'cont') tcPr.vMerge = {} as wml.TcPrInner.VMerge;
  else delete tcPr.vMerge;
}
