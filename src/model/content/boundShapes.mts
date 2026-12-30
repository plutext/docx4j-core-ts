// CR-002 section 73: what a content control bound to custom XML is round, and what follows from it. Word 365 reads a
// control bound by `w:dataBinding` as plain text, whatever its type, and a plain-text control can't hold a table row, more
// than one cell or, bound, more than one paragraph: Word says it found unreadable content in such a file, and its repair
// drops the rest (docx4j-python's Word rounds cr049-w0, cr049-w1 and cr049-w2; its CR-049 sections 7.1 to 7.3; check 56 here
// for a block control). So is a list, a combo box, a date or a check box; and rich text bound by `w15:dataBinding` to plain text,
// which Word opens without a word, it cuts to one paragraph all the same (the round core-ts-bound-kinds). The rules are docx4j's
// CR-106 and docx4j-python's CR-049, and the portfolio's policy, docs/bound_controls_round_more_than_one_value.md (decided
// 2026-12-30, P1 to P11; its rule 3 is `leftShapeOf`):
//
// - round **one paragraph**, or **one cell** (a cell control's, or a block control's table of one cell): a value's place,
//   holding one paragraph, as a bound block control does (section 61), whatever its kind. Several paragraphs are lines of the
//   old value, and a fill leaves one;
// - round **more than one value's place**, a row, several cells, a table of several, a table with something beside it, a cell
//   holding a table, or other controls: left as it is by the binding, nothing in it deleted, and never read back into the data.
//
// Nothing here makes such a file (the policy's rule 8, CR-002 section 75): a control isn't bound where it holds another
// (`XmlMapping`), and nothing puts one in a control bound to a value (`refuseNestedControl`).
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type * as mce from '@docx4j/generated-objects-ts/modules/org_docx4j_mce';
import { sdtProperty, sdtKindOf, textOf, walkAll } from '@docx4j/generated-objects-ts/builders/wml';
import { type Element, typeNameOf, childrenOf, branchListsOf, cellsOf, rowsOf, ALTERNATE_CONTENT, BLOCK_LEVEL_TYPES, SDT_TYPES } from './tree.mjs';
import { holdsFlatOpc } from '../customxml/bindings.mjs';
import { controlViewOf, isBoundBlockControl, type ContentControl } from './ContentControl.mjs';
import { commentReferencesIn } from './TrackedChange.mjs';
import { queueRelationshipRemovals, relationshipIdsIn, type RelationshipRemovals } from './relationships.mjs';
import { liftMarkers, type ValuePlace } from './markers.mjs';
import type { Body } from './Body.mjs';

const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';
const P = 'org_docx4j_wml.P';
const TBL = 'org_docx4j_wml.Tbl';
const TR = 'org_docx4j_wml.Tr';
const TC = 'org_docx4j_wml.Tc';
/** What stands among a table's rows and a row's cells besides markers. */
const ROW_ITEMS = new Set([TR, 'org_docx4j_wml.CTSdtRow', 'org_docx4j_wml.CTCustomXmlRow', ALTERNATE_CONTENT]);
const CELL_ITEMS = new Set([TC, 'org_docx4j_wml.CTSdtCell', 'org_docx4j_wml.CTCustomXmlCell', ALTERNATE_CONTENT]);
/** What may stand beside a cell's paragraph without being a block of its own: a bookmark's, a comment's or a move's markers. */
const MARKERS = new Set(['org_docx4j_wml.ProofErr', 'org_docx4j_wml.RangePermissionStart', 'org_docx4j_wml.CTPerm', 'org_docx4j_wml.CTBookmark',
  'org_docx4j_wml.CTMarkupRange', 'org_docx4j_wml.CTMoveBookmark', 'org_docx4j_wml.CTMoveFromRangeEnd', 'org_docx4j_wml.CTMoveToRangeEnd',
  'org_docx4j_wml.CommentRangeStart', 'org_docx4j_wml.CommentRangeEnd', 'org_docx4j_wml.CTTrackChange', 'org_docx4j_wml.CTMarkup']);

/** Whether an item among a row's content is a cell, or holds some. */
export function isCellItem(item: Element): boolean {
  return CELL_ITEMS.has(typeNameOf(item) ?? '');
}

/** Whether an item among a cell's content, or a control's, is a block, a marker beside one not. */
export function isBlockItem(item: Element): boolean {
  const tn = typeNameOf(item) ?? '';
  return tn === ALTERNATE_CONTENT || (BLOCK_LEVEL_TYPES.has(tn) && !MARKERS.has(tn));
}

/**
 * The kinds that hold structure rather than a value. Word maps a repeating section to a node set and repeats what is
 * inside it, so none of these is filled, cut or refused a binding for what it is round (CR-002 section 12).
 */
export const CONTAINER_KINDS: ReadonlySet<string> = new Set(['RepeatingSection', 'RepeatingSectionItem', 'Group', 'BuildingBlockGallery']);

/** The kinds besides plain text whose value is their paragraph's text. */
const VALUE_KINDS: ReadonlySet<string> = new Set(['DatePicker', 'DropDownList', 'ComboBox']);

/** Every kind that shows its node's value, as docx4j-python's `VALUE_KINDS`: not a container, nor a picture. */
const SHOWN_KINDS: ReadonlySet<string> = new Set(['RichText', 'PlainText', 'CheckBox', ...VALUE_KINDS]);

/** Whether a `w:sdtPr` has a binding, `w:dataBinding` or Word 2013's `w15:dataBinding`. */
function hasBinding(pr: wml.SdtPr | undefined): boolean {
  return sdtProperty(pr, 'dataBinding') !== undefined || sdtProperty(pr, 'dataBinding', W15_NS) !== undefined;
}

/** The text of the node a control is bound to; undefined where none is resolved, the custom XML parts not loaded among the reasons. */
function nodeTextOf(control: ContentControl): string | undefined {
  try {
    return control.xmlMapping.customXmlNode?.text;
  } catch {
    return undefined;   // the parts aren't parsed, or the XPath can't be evaluated
  }
}

/** The rows and the cells a control holds itself, through the controls in it; of an `mc:AlternateContent`, the branch with most (docx4j's `rowsAndCells`). */
function rowsAndCells(content: readonly Element[]): { rows: number; cells: number } {
  let rows = 0;
  let cells = 0;
  for (const item of content) {
    const tn = typeNameOf(item);
    if (tn === TR) rows++;
    else if (tn === TC) cells++;
    else if (tn !== undefined && SDT_TYPES.has(tn)) {
      const inner = rowsAndCells((item.value as { sdtContent?: { content?: Element[] } }).sdtContent?.content ?? []);
      rows += inner.rows;
      cells += inner.cells;
    } else if (tn === ALTERNATE_CONTENT) {
      const branches = branchListsOf(item.value as mce.AlternateContent, 'every').map(rowsAndCells);
      rows += Math.max(0, ...branches.map((b) => b.rows));
      cells += Math.max(0, ...branches.map((b) => b.cells));
    }
  }
  return { rows, cells };
}

/** Whether a row or cell control is round a table row, or several cells; undefined for any other (docx4j's `isBoundRowOrCells`, the binding aside). */
export function roundRowOrCells(control: ContentControl): 'row' | 'cells' | undefined {
  const { rows, cells } = rowsAndCells(control.content);
  return rows > 0 ? 'row' : cells > 1 ? 'cells' : undefined;
}

/** The same, a block control round a table of more than one cell counted as round several cells: what a plain-text control can't hold, bound or not. */
export function holdsRowOrCells(control: ContentControl): 'row' | 'cells' | undefined {
  if (control.form !== 'Block') return roundRowOrCells(control);
  return tableCellCount(control.content) > 1 ? 'cells' : undefined;
}

/** How many cells the tables among these blocks have, a table inside a cell not looked into. */
export function tableCellCount(blocks: readonly Element[]): number {
  let count = 0;
  for (const block of blocks) {
    if (typeNameOf(block) !== TBL) continue;
    for (const row of rowsOf(block.value as object, 'every')) count += cellsOf(row.element.value, 'every').length;
  }
  return count;
}

/** The one cell a control is round: a cell control's, or that of a block control whose only block is a table of one cell. */
export function roundOneCell(control: ContentControl): wml.Tc | undefined {
  const content = control.content;
  if (control.form === 'Cell') {
    const cells = content.filter(isCellItem);
    return cells.length === 1 && typeNameOf(cells[0]!) === TC ? cells[0]!.value as wml.Tc : undefined;
  }
  if (control.form !== 'Block') return undefined;
  const blocks = content.filter(isBlockItem);
  if (blocks.length !== 1 || typeNameOf(blocks[0]!) !== TBL) return undefined;
  const rows = (childrenOf(blocks[0]!.value as object) ?? []).filter((e) => ROW_ITEMS.has(typeNameOf(e) ?? ''));
  if (rows.length !== 1 || typeNameOf(rows[0]!) !== TR) return undefined;
  const cells = (childrenOf(rows[0]!.value as object) ?? []).filter(isCellItem);
  return cells.length === 1 && typeNameOf(cells[0]!) === TC ? cells[0]!.value as wml.Tc : undefined;
}

/** Whether these blocks hold a table, in an `mc:AlternateContent`'s branch or a `w:customXml` too. */
function holdsTable(blocks: readonly Element[]): boolean {
  return blocks.some((block) => {
    const tn = typeNameOf(block);
    if (tn === TBL) return true;
    if (tn === ALTERNATE_CONTENT) return branchListsOf(block.value as mce.AlternateContent, 'every').some(holdsTable);
    return tn === 'org_docx4j_wml.CTCustomXmlBlock' && holdsTable(childrenOf(block.value as object) ?? []);
  });
}

/**
 * Whether a control is an OpenDoPE position condition, `od:RptPosCon` in its tag (docx4j's `BINDING_ROLE_RPT_POS_CON`): the
 * XPath of its `w:dataBinding` says for which of a repeat's items the content is kept (`position()=last()`), and is no value.
 * So nothing is filled from it or read back into the data, and none of the rules for a bound cell applies to it.
 */
export function isPositionCondition(control: ContentControl): boolean {
  return control.tag.includes('od:RptPosCon');
}

/**
 * The one cell a control is round where that is a value's place (section 73): not one that holds a table too, which is more
 * than a value, nor a position condition's.
 */
export function valueCellOf(control: ContentControl): wml.Tc | undefined {
  const cell = roundOneCell(control);
  return cell && !holdsTable(childrenOf(cell) ?? []) && !isPositionCondition(control) ? cell : undefined;
}

/** What a bound control is round, where that is more than one value's place. */
export type LeftShape = 'row' | 'cells' | 'table' | 'tableAndMore' | 'nestedTable' | 'controls' | 'typedTable';

/**
 * What a bound control is round where the binding leaves it as it is, in both directions, with a note, or undefined for one
 * holding a value's place, and for a container (the policy's rule 3; docx4j's `isBoundRowOrCells`, CR-106). Word's repair of
 * such a file deletes all but one place, which a template's content is not for. `typedTable` is a date, a list, a check box or
 * a `w15:dataBinding` round a table of one cell, which nothing here fills. A repeating section wraps rows by design, and
 * another container, or a picture, is judged by its rows and cells alone.
 */
export function leftShapeOf(control: ContentControl): LeftShape | undefined {
  const type = control.type;
  if (type === 'RepeatingSection' || type === 'RepeatingSectionItem') return undefined;
  const round = roundRowOrCells(control);
  if (round) return round;
  if (CONTAINER_KINDS.has(type) || type === 'Picture') return undefined;
  if (control.contentControls.length > 0) return 'controls';
  if (control.form === 'Cell') return holdsTable(childrenOf(roundOneCell(control) ?? {}) ?? []) ? 'nestedTable' : undefined;
  if (control.form !== 'Block' || !holdsTable(control.content)) return undefined;
  if (tableCellCount(control.content) > 1) return 'table';
  if (control.content.filter(isBlockItem).length > 1) return 'tableAndMore';
  const cell = roundOneCell(control);
  if (!cell) return 'table';
  if (holdsTable(childrenOf(cell) ?? [])) return 'nestedTable';
  return isBoundAsText(control) ? undefined : 'typedTable';
}

/**
 * Whether Word reads a control as plain text for its binding: `w:dataBinding`, with no type, `w:text` or `w:richText`, its
 * node no Flat OPC package (Word's own rich-text binding). A node not resolved, the custom XML parts not loaded, counts as none.
 */
export function isBoundAsText(control: ContentControl): boolean {
  const pr = control.sdt.sdtPr;
  if (sdtProperty(pr, 'dataBinding') === undefined) return false;
  const kind = sdtKindOf(pr);
  if (kind !== 'RichText' && kind !== 'PlainText') return false;
  return !holdsFlatOpc(nodeTextOf(control) ?? '');   // where the parts aren't parsed, the rule applies
}

/**
 * Whether a control is bound by `w15:dataBinding`, Word's rich-text binding, to a node holding text (CR-002 section 75). Word
 * shows that text in one paragraph, whatever the control held, and drops the rest without a word (the round
 * core-ts-bound-kinds). A node holding a whole document, Flat OPC, is Word's own rich text and isn't this, nor is one not
 * resolved, which can't be told from it; nor an explicit `w:richText`, which the binding leaves alone both ways.
 */
export function isW15BoundToText(control: ContentControl): boolean {
  const pr = control.sdt.sdtPr;
  if (sdtProperty(pr, 'dataBinding') !== undefined || sdtProperty(pr, 'dataBinding', W15_NS) === undefined) return false;
  if (!SHOWN_KINDS.has(sdtKindOf(pr)) || sdtProperty(pr, 'richText') !== undefined || isPositionCondition(control)) return false;
  const text = nodeTextOf(control);
  return text !== undefined && !holdsFlatOpc(text);
}

/**
 * The one cell a bound control is round, where that is a value's place: by `w:dataBinding`, whatever the control's kind, or a
 * cell control's by `w15:dataBinding` to text; one of those round a table of one cell isn't filled (`leftShapeOf`).
 */
export function boundCellOf(control: ContentControl): wml.Tc | undefined {
  const bound = sdtProperty(control.sdt.sdtPr, 'dataBinding') !== undefined || (control.form === 'Cell' && isW15BoundToText(control));
  return bound ? valueCellOf(control) : undefined;
}

/**
 * Whether a control round one cell is what `isBoundBlockControl` is at block level: Word opens a bound one silently while
 * its cell holds one paragraph, and repairs one holding more, whatever its type (docx4j-python's round cr049-w0).
 */
export function isBoundCellControl(control: ContentControl): boolean {
  return valueCellOf(control) !== undefined && isBoundAsText(control) && control.contentControls.length === 0;
}

/** Whether Word holds a control to one paragraph and reads it as plain text: a bound block control, or one round one cell. */
export function isValueControl(control: ContentControl): boolean {
  return isBoundBlockControl(control) || isBoundCellControl(control);
}

/** The kinds besides plain text Word repairs a file for where one bound by `w:dataBinding` holds two paragraphs (the round core-ts-bound-kinds). */
const HELD_KINDS: ReadonlySet<string> = new Set([...VALUE_KINDS, 'CheckBox']);

/** The bound control round this one cell, the cell a value's place (`boundCellOf`). */
export function boundCellControlOf(tc: object | undefined, body: Body): ContentControl | undefined {
  type Node = { TYPE_NAME?: string; PARENT?: Node };
  const cell = tc as Node | undefined;
  if (cell?.TYPE_NAME !== TC) return undefined;
  let content = cell.PARENT;
  // a table of one cell in a block control
  if (content?.TYPE_NAME === TR && content.PARENT?.TYPE_NAME === TBL) content = content.PARENT.PARENT;
  const sdt = content?.PARENT;
  if (sdt?.TYPE_NAME === undefined || !SDT_TYPES.has(sdt.TYPE_NAME)) return undefined;
  if (!hasBinding((sdt as { sdtPr?: wml.SdtPr }).sdtPr)) return undefined;
  const control = viewOf(sdt, body);
  return control && boundCellOf(control) === (tc as wml.Tc) ? control : undefined;
}

/** The control Word holds to one paragraph whose blocks `holder` holds: a block control's content, or the cell one is round. */
export function valueControlOf(holder: object | undefined, body: Body): ContentControl | undefined {
  const owner = holder as { TYPE_NAME?: string; PARENT?: { TYPE_NAME?: string } } | undefined;
  if (owner?.TYPE_NAME === TC) {
    const control = boundCellControlOf(owner, body);
    return control && isBoundCellControl(control) ? control : undefined;
  }
  if (owner?.TYPE_NAME !== 'org_docx4j_wml.SdtContentBlock' || owner.PARENT?.TYPE_NAME !== 'org_docx4j_wml.SdtBlock') return undefined;
  const control = viewOf(owner.PARENT, body);
  return control && isBoundBlockControl(control) ? control : undefined;
}

/**
 * The bound control Word holds to one paragraph, whatever its kind, whose blocks `holder` holds: one it reads as plain text
 * (`valueControlOf`), a list, a combo box, a date or a check box (section 73), or one bound by `w15:dataBinding` to text, of
 * which Word drops the rest (section 75). What would give it another block is refused.
 */
export function heldControlOf(holder: object | undefined, body: Body): ContentControl | undefined {
  const value = valueControlOf(holder, body);
  if (value) return value;
  const owner = holder as { TYPE_NAME?: string; PARENT?: { TYPE_NAME?: string; sdtPr?: wml.SdtPr } } | undefined;
  const sdt = owner?.TYPE_NAME === 'org_docx4j_wml.SdtContentBlock' && owner.PARENT?.TYPE_NAME === 'org_docx4j_wml.SdtBlock' ? owner.PARENT : undefined;
  const control = sdt ? (hasBinding(sdt.sdtPr) ? viewOf(sdt, body) : undefined) : boundCellControlOf(holder, body);
  if (!control || control.contentControls.length > 0 || isPositionCondition(control)) return undefined;
  if (isW15BoundToText(control)) return leftShapeOf(control) ? undefined : control;
  return HELD_KINDS.has(sdtKindOf(control.sdt.sdtPr)) && sdtProperty(control.sdt.sdtPr, 'dataBinding') !== undefined ? control : undefined;
}

/**
 * The bound control whose one paragraph a Replace over all that `holder` holds writes in place (section 73): one Word holds
 * to a paragraph, a check box too, though its value isn't its text: tracked, a new paragraph would be its second (section 75).
 * One holding a table is replaced whole, by one paragraph.
 */
export function replacedInPlace(holder: object | undefined, body: Body): ContentControl | undefined {
  const control = heldControlOf(holder, body);
  return control && !holdsTable(childrenOf(holder!) ?? []) ? control : undefined;
}

/** Whether a `w:sdt` value has a binding whose node a text write in it writes, by either element; a container's isn't. */
export function writesItsNode(sdt: { sdtPr?: wml.SdtPr }): boolean {
  return hasBinding(sdt.sdtPr) && !CONTAINER_KINDS.has(sdtKindOf(sdt.sdtPr));
}

/** The bound controls that hold `o`, the nearest first: those whose node a text write in it writes (CR-002 section 63, D7; section 75). */
export function boundControlsAround(o: object | undefined, body: Body): ContentControl[] {
  const out: ContentControl[] = [];
  for (let at = o as { TYPE_NAME?: string; PARENT?: object; sdtPr?: wml.SdtPr } | undefined; at; at = at.PARENT as typeof at) {
    if (at.TYPE_NAME === undefined || !SDT_TYPES.has(at.TYPE_NAME) || !writesItsNode(at)) continue;
    const control = viewOf(at, body);
    if (control) out.push(control);
  }
  return out;
}

/**
 * Whether a control is bound to a value, by either binding, so that Word shows the value in place of what it holds: not an
 * OpenDoPE position condition, a container or a picture, nor one whose node holds a whole document, which may hold anything.
 */
export function isBoundToValue(control: ContentControl): boolean {
  const pr = control.sdt.sdtPr;
  if (!hasBinding(pr) || !SHOWN_KINDS.has(sdtKindOf(pr)) || isPositionCondition(control)) return false;
  const text = nodeTextOf(control);
  // a w15:dataBinding's node not resolved may hold a document
  return text === undefined ? sdtProperty(pr, 'dataBinding') !== undefined : !holdsFlatOpc(text);
}

/** The innermost control bound to a value that `o` is, or is in; undefined for none. */
export function valueBoundAround(o: object | undefined, body: Body): ContentControl | undefined {
  for (let at = o as { TYPE_NAME?: string; PARENT?: object; sdtPr?: wml.SdtPr } | undefined; at; at = at.PARENT as typeof at) {
    if (at.TYPE_NAME === undefined || !SDT_TYPES.has(at.TYPE_NAME) || !hasBinding(at.sdtPr)) continue;
    const control = viewOf(at, body);
    if (control && isBoundToValue(control)) return control;
  }
  return undefined;
}

/** Whether any of these items is a content control, or holds one, at any depth. */
export function holdsControl(items: readonly Element[]): boolean {
  let found = false;
  for (const item of items) {
    walkAll(item, (object) => { if (SDT_TYPES.has((object as { TYPE_NAME?: string }).TYPE_NAME ?? '')) found = true; },
      (node) => { if (node.localName === 'sdt') found = true; });
    if (found) return true;
  }
  return false;
}

/** Why a control can't go in one bound to a value, in words (the policy's rule 8; docx4j-python's rounds cr014-nc: `para-text`, `run-text`, `w15-para`). */
export function nestedControlProblem(outer: ContentControl): string {
  const w15 = sdtProperty(outer.sdt.sdtPr, 'dataBinding') === undefined;
  return `this is inside a content control bound to custom XML (${outer.xmlMapping.xpath}), and Word shows the value in place of what one holds: it `
    + `${w15 ? 'drops the inner control when it opens the file' : "can't open a file where one holds another control without repairing it, which deletes the inner one"} `
    + '(CR-002 section 75); put the controls side by side, or remove the outer one\'s binding first (xmlMapping.delete())';
}

function viewOf(sdt: object, body: Body): ContentControl | undefined {
  try {
    return controlViewOf(sdt, body);
  } catch {
    return undefined;   // not where its PARENT says
  }
}

/** What a cut took: the blocks that went, and whether any held text. */
export interface Cut {
  blocks: number;
  text: boolean;
  /** The bookmarks and comments that went with them, in words. */
  lost: string[];
}

/** Where a bound control's value goes, and the blocks beside it that a cut takes: undefined where it holds no paragraph. */
export function valuePlaceOf(control: ContentControl): ValuePlace | undefined {
  if (control.form === 'Run') return { replaced: control.content };
  const cell = valueCellOf(control);
  const list = cell ? childrenOf(cell) : control.form === 'Block' ? control.content : undefined;
  const paragraph = list?.find((e) => typeNameOf(e) === P);
  if (!list || !paragraph) return undefined;
  return { replaced: list.filter(isBlockItem), paragraph, list, owner: cell ?? (control.sdt.sdtContent as object) };
}

/**
 * Cuts what a bound control holds to one paragraph, its first, as docx4j's `applyBoundContent` does and as Word keeps one: in
 * the one cell it is round, whose own properties stay, or in a block control. The rest are lines of the old value (the
 * policy's rule 2); a control round more than a value's place isn't cut (`leftShapeOf`). A bookmark's, a comment's or a
 * permission's marker beside the paragraph stays: its other half may be outside the control. What goes takes the relationships
 * and comments only it used with it, on save. Returns what went, undefined where there was nothing to cut.
 */
export function cutToValuePlace(control: ContentControl): Cut | undefined {
  const place = valuePlaceOf(control);
  if (!place?.list) return undefined;
  const { list, paragraph } = place;
  const gone = place.replaced.filter((item) => item !== paragraph);
  if (gone.length === 0) return undefined;
  // a bookmark round all of it, or reaching out of it, stays, round what does (section 77)
  const lost = liftMarkers(control, place);
  const cut: Cut = { blocks: gone.length, text: gone.some((item) => textOf(item.value as object).trim() !== ''), lost };
  removeItems(control.parentBody, list, gone);
  return cut;
}

/**
 * Items taken out of a list: the relationships only they used (a picture's image) and the comments whose references they
 * held go when the package is saved, as a deletion's do.
 */
export function removeItems(body: Body, list: Element[], items: readonly Element[]): void {
  const pkg = body.package_ as { pendingRelationshipRemovals?: RelationshipRemovals; pendingCommentRemovals?: Set<number> } | undefined;
  const ids = new Set<string>();
  relationshipIdsIn(items, ids);
  if (ids.size > 0) queueRelationshipRemovals(pkg?.pendingRelationshipRemovals, body.part, ids);
  if (pkg?.pendingCommentRemovals) commentReferencesIn(items, pkg.pendingCommentRemovals);
  for (const item of items) {
    const at = list.indexOf(item);
    if (at >= 0) list.splice(at, 1);
  }
}
