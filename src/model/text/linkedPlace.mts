// CR-012 section 27.4: what a content control bound to a value is round, for the reading: docx4j's `LinkedPlace` (its
// CR-106), over the trees. Round one value's place (a paragraph, several, one cell, a table of one cell) a control reads as
// its value; round more (a row, several cells, a larger table, a table with something beside it, a cell holding a table,
// other controls) as what is stored, Word reading such a file only through a repair that deletes the rest (the portfolio's
// policy, docs/bound_controls_round_more_than_one_value.md, rules 1 and 4). The binding's own rule is `leftShapeOf` in
// content/boundShapes.mts, over the content API's views; test/bound-reading.test.mjs holds the two together (rule 6).
import type * as mce from '@docx4j/generated-objects-ts/modules/org_docx4j_mce';
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { type Element, typeNameOf, childrenOf, branchListsOf, runItemsOf, ALTERNATE_CONTENT, SDT_TYPES } from '../content/tree.mjs';

const P = 'org_docx4j_wml.P';
const R = 'org_docx4j_wml.R';
const TBL = 'org_docx4j_wml.Tbl';
const TR = 'org_docx4j_wml.Tr';
const TC = 'org_docx4j_wml.Tc';
const SDT_ROW = 'org_docx4j_wml.CTSdtRow';
const ALT_CHUNK = 'org_docx4j_wml.CTAltChunk';
/** `w:customXml`, which adds nothing of its own at any level. */
const CUSTOM_XML = new Set(['org_docx4j_wml.CTCustomXmlBlock', 'org_docx4j_wml.CTCustomXmlRow', 'org_docx4j_wml.CTCustomXmlCell']);
const BLOCK_CONTROLS = new Set(['org_docx4j_wml.SdtBlock', SDT_ROW, 'org_docx4j_wml.CTSdtCell']);
/** A block, a row, a cell, a control round one, or an `mc:AlternateContent`: what isn't a marker (docx4j `isPlace`). */
const PLACES = new Set([P, TBL, TR, TC, ...BLOCK_CONTROLS, ALTERNATE_CONTENT]);

/**
 * The parameters of an OpenDoPE tag that states structure: a control with one isn't content of its own (the policy's P3), and
 * processing leaves such controls round the fields it fills.
 */
const STRUCTURE = ['od:condition', 'od:repeat', 'od:rptd', 'od:RptPosCon', 'od:component', 'od:resultConditionFalse', 'od:resultRepeatZero'];

/** A `w:sdt` at any level, as its place is judged. */
export interface Control { TYPE_NAME?: string; sdtPr?: wml.SdtPr; sdtContent?: { content?: unknown[] } }

const contentOf = (sdt: Control): Element[] => (sdt.sdtContent?.content ?? []) as Element[];
const branchesOf = (item: Element): Element[][] => branchListsOf(item.value as mce.AlternateContent, 'every');

/** A control's `w:tag`, or ''. */
export function tagOf(pr: wml.SdtPr | undefined): string {
  const tag = (pr?.rPrOrAliasOrLock as Element[] | undefined)?.find((o) => o.name?.localPart === 'tag');
  return (tag?.value as { val?: string } | undefined)?.val ?? '';
}

/** Whether a tag states OpenDoPE structure, and no value. */
const isStructure = (tag: string): boolean => STRUCTURE.some((s) => tag.includes(s));

interface Counted { rows: number; cells: number; tables: number; others: number }

/** What a control is round (docx4j `LinkedPlace`). */
export class LinkedPlace {
  /** Rows outside a table, cells, tables, and paragraphs or altChunks beside them, a cell not looked into. */
  private readonly counted: Counted = { rows: 0, cells: 0, tables: 0, others: 0 };
  /** Whether a cell holds a table. */
  private nestedTable = false;
  /** Whether it holds nothing but a control: Word's repair then leaves the inner one, where otherwise it leaves the outer. */
  readonly onlyAControl: boolean;
  /** Whether it holds other controls, those which only state OpenDoPE structure aside, or nothing but one. */
  readonly controls: boolean;

  constructor(private readonly sdt: Control) {
    const content = contentOf(sdt);
    this.count(content, false, this.counted);
    const first = content.find((item) => PLACES.has(typeNameOf(item) ?? ''));
    const { rows, cells, tables } = this.counted;
    this.onlyAControl = first !== undefined && BLOCK_CONTROLS.has(typeNameOf(first)!) && rows + cells + tables === 0
      && !content.some((item) => [P, ALT_CHUNK, ALTERNATE_CONTENT].includes(typeNameOf(item) ?? ''));
    this.controls = this.onlyAControl || holdsControl(content);
  }

  /** Whether it stands round more than one value's place. A row control does always. */
  get holdsMoreThanOneValue(): boolean {
    const { rows, cells, tables, others } = this.counted;
    return this.sdt.TYPE_NAME === SDT_ROW || this.controls || this.nestedTable || rows > 0 || cells > 1 || (tables > 0 && (cells !== 1 || others > 0));
  }

  private count(content: readonly Element[], inTable: boolean, into: Counted): void {
    for (const item of content) {
      const tn = typeNameOf(item) ?? '';
      if (tn === TR) {
        if (!inTable) into.rows++;
        this.count(childrenOf(item.value as object) ?? [], true, into);
      } else if (tn === TC) {
        into.cells++;
        if (holdsTable(childrenOf(item.value as object) ?? [])) this.nestedTable = true;
      } else if (tn === TBL) {
        into.tables++;
        this.count(childrenOf(item.value as object) ?? [], true, into);
      } else if (tn === P || tn === ALT_CHUNK) {
        into.others++;
      } else if (SDT_TYPES.has(tn) || CUSTOM_XML.has(tn)) {
        this.count(childrenOf(item.value as object) ?? [], inTable, into);
      } else if (tn === ALTERNATE_CONTENT) {
        // its branches are versions of one thing: the one with most counts
        const branches = branchesOf(item).map((branch) => {
          const counted: Counted = { rows: 0, cells: 0, tables: 0, others: 0 };
          this.count(branch, inTable, counted);
          return counted;
        });
        for (const k of ['rows', 'cells', 'tables', 'others'] as const) into[k] += Math.max(0, ...branches.map((b) => b[k]));
      }
    }
  }
}

/** Whether these blocks hold a table, through controls and in any branch, a cell not looked into. */
function holdsTable(content: readonly Element[]): boolean {
  return content.some((item) => {
    const tn = typeNameOf(item) ?? '';
    if (tn === TBL) return true;
    if (SDT_TYPES.has(tn) || CUSTOM_XML.has(tn)) return holdsTable(childrenOf(item.value as object) ?? []);
    return tn === ALTERNATE_CONTENT && branchesOf(item).some(holdsTable);
  });
}

/** Whether there is a control in this content, at any depth and in any branch, but for those which only state OpenDoPE structure; a text box isn't looked into, which the binding doesn't reach. */
function holdsControl(content: readonly Element[]): boolean {
  return content.some((item) => {
    const tn = typeNameOf(item) ?? '';
    if (tn === '' || tn === R) return false;
    if (SDT_TYPES.has(tn)) {
      const sdt = item.value as Control;
      return !isStructure(tagOf(sdt.sdtPr)) || holdsControl(contentOf(sdt));
    }
    if (tn === ALTERNATE_CONTENT) return branchesOf(item).some(holdsControl);
    const v = item.value as object;
    return holdsControl(childrenOf(v) ?? runItemsOf(v) ?? []);
  });
}
