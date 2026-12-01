// CR-036: what Inspect.of found (WD section 9; docx4j's Inspection, CR-050): the findings in docx4j's order, the counts
// of their groups for an output, whether the inspection is complete, what it skipped or could not decide, and what it
// does not detect.
import type { TextOptions } from './TextOptions.mjs';
import { InspectFinding, type InspectCapability, type InspectFormat, type InspectGroup } from './InspectFinding.mjs';
import { InspectEntry, InspectReason } from './InspectRun.mjs';

/** `COMPLETE`, or `PARTIAL` when anything was skipped (REQ-907; docx4j's `Inspection.Status`). */
export type InspectStatus = 'COMPLETE' | 'PARTIAL';

/** The number of findings in each group for an output (REQ-903, CR-050 D14; docx4j's `Inspection.Counts`). */
export interface InspectCounts {
  /** In the output, and not seen by a person: the count an agent reading the text needs before it acts on it. */
  readonly unseen: number;
  readonly omitted: number;
  readonly active: number;
  readonly info: number;
  /** Whether these are lower bounds: the inspection was `PARTIAL`. */
  readonly lowerBound: boolean;
}

/**
 * What an inspection does not detect (REQ-904, CR-050 section 2.6), each statement starting with its identifier: docx4j
 * 17.3.7's statements, the identifiers the WD's.
 */
export const INSPECT_LIMITATIONS: readonly string[] = Object.freeze([
  'layout.covered: an object covered by another object is not detected.',
  'layout.position: a position only a layout can settle is not judged (a shape placed relative to a paragraph'
    + ' that is on the page or not depending on where the paragraph falls); it is an undecided entry.',
  'layout.clipped: text clipped by a fixed-height row or frame is not detected.',
  'background.image: text whose background is an image, or a background the inspector cannot determine, is not'
    + ' compared with its colour.',
  'font.careful_swap: an embedded face whose glyphs are swapped with care (each letter given another\'s glyph,'
    + ' every glyph unique, of ordinary width and unnamed) is not detected; only recognising each glyph'
    + ' would see it. font.embedded marks the text such a face draws.',
  'payload.opaque: the content of a payload not decoded by design (an ActiveX control\'s binary, an OLE binary'
    + ' other than a plain-text package, a VBA project, a part of an unknown type) is not inspected.',
  'chart.workbook: a chart\'s embedded workbook is not inspected.',
  'image.text: the text a picture draws is read only where it is characters an SVG\'s <text> elements or a'
    + ' metafile\'s text records hold (image.svg_text, image.metafile_text). Not detected: a raster image\'s'
    + ' pixels; an SVG\'s text drawn as outlines, or whether its text is painted where the picture shows it'
    + ' (viewBox, paint, opacity, display, a <text> in <defs> no <use> draws); a metafile\'s EMR_POLYTEXTOUT,'
    + ' EMR_SMALLTEXTOUT and EMF+ DrawString records, an ExtTextOut record of glyph indices (ETO_GLYPH_INDEX), a'
    + ' META_TEXTOUT, META_EXTTEXTOUT or EMR_EXTTEXTOUTA record drawn with a SYMBOL-charset font (an'
    + ' EMR_EXTTEXTOUTW record is read whatever its font), and a metafile inside an OLE object\'s binary'
    + ' (payload.opaque).',
  'value.unmeasured: an integer attribute is checked against Word\'s storage width only where docx4j CR-066\'s probe'
    + ' measured the attribute (word-integer-storage.tsv); an ST_TwipsMeasure attribute no round measured'
    + ' (w:gridCol/@w:w, the drawing grid, w:object\'s extent, a frameset\'s splitbar) is reported outside'
    + ' -32768..65535 only, with word_reads=changed; ids, counts, EMUs and w:fitText are not checked.',
  'intent: no finding says whether its text is, or is not, an attack.',
]);

const GROUPS: readonly InspectGroup[] = ['unseen', 'omitted', 'active', 'info'];

/**
 * What `Inspect.of` found (WD section 9, CR-050; docx4j's `Inspection`, its getters properties here): the findings, in
 * the order of CR-050 section 2.4 (the stored stories in document order, then the inventory by part name); the counts of
 * their groups for an output; whether the inspection is complete, and what it skipped or could not decide; and what it
 * does not detect.
 */
export class Inspection {
  static readonly DEPTH = InspectReason.DEPTH;
  static readonly NOT_DECODED = InspectReason.NOT_DECODED;
  static readonly UNREADABLE = InspectReason.UNREADABLE;
  static readonly UNEXPECTED_ROOT = InspectReason.UNEXPECTED_ROOT;
  static readonly LIMIT_PAYLOAD_BYTES = InspectReason.LIMIT_PAYLOAD_BYTES;
  static readonly LIMIT_TOTAL_BYTES = InspectReason.LIMIT_TOTAL_BYTES;
  static readonly LIMIT_ELEMENTS = InspectReason.LIMIT_ELEMENTS;
  static readonly LIMIT_FINDINGS = InspectReason.LIMIT_FINDINGS;
  static readonly BACKGROUND_INDETERMINATE = InspectReason.BACKGROUND_INDETERMINATE;
  static readonly POSITION_INDETERMINATE = InspectReason.POSITION_INDETERMINATE;
  static readonly POSITION_NO_SECTION = InspectReason.POSITION_NO_SECTION;
  /** What an inspection does not detect (REQ-904), each statement starting with its identifier. */
  static readonly LIMITATIONS = INSPECT_LIMITATIONS;

  /** Every finding, at most 10,000. */
  readonly findings: readonly InspectFinding[];
  /** What was not inspected, and why: the first 1,000; `skippedBeyond` counts the rest. */
  readonly skipped: readonly InspectEntry[];
  /** What a rule could not settle (a background, a position): not findings, and not a reason to be partial. */
  readonly undecided: readonly InspectEntry[];

  /** @internal */
  constructor(findings: readonly InspectFinding[], skipped: readonly InspectEntry[], readonly skippedBeyond: number,
    undecided: readonly InspectEntry[]) {
    this.findings = Object.freeze([...findings]);
    this.skipped = Object.freeze([...skipped]);
    this.undecided = Object.freeze([...undecided]);
  }

  /** `PARTIAL` when anything was skipped; a partial report never reads as a clean one. */
  get status(): InspectStatus {
    return this.skipped.length === 0 ? 'COMPLETE' : 'PARTIAL';
  }

  /** `INSPECT_LIMITATIONS`. */
  get limitations(): readonly string[] {
    return INSPECT_LIMITATIONS;
  }

  /**
   * The number of findings in each group for an output: its options (undefined for the defaults), its format, and what
   * its extraction had (none here: this package has no HTML reader, so an extraction made here has no capability). Lower
   * bounds where the inspection is `PARTIAL`.
   */
  counts(options: TextOptions | undefined, format: InspectFormat, capabilities?: ReadonlySet<InspectCapability>): InspectCounts {
    const n: Record<InspectGroup, number> = { unseen: 0, omitted: 0, active: 0, info: 0 };
    for (const f of this.findings) n[f.group(options, format, capabilities)]++;
    return Object.freeze({ ...pick(n), lowerBound: this.status === 'PARTIAL' });
  }
}

function pick(n: Record<InspectGroup, number>): Record<InspectGroup, number> {
  const out = {} as Record<InspectGroup, number>;
  for (const g of GROUPS) out[g] = n[g];
  return out;
}
