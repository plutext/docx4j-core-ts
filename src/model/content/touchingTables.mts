// CR-038 section 7.1: tables that touch, as Word reads them (docx4j CR-098's rule R3, its TouchingTables' decision).
//
// Two tables with nothing but bookmarks between them (`</w:tbl><w:tbl>`) are one table in Word unless a table-wide property
// keeps them apart: their style (no w:tblStyle is the default table style), their float (w:tblpPr), their direction
// (w:bidiVisual), their effective layout (w:tblLayout, else the old one of a w:tblPrChange Word keeps), or each carrying a
// w:tblPrChange Word keeps. A paragraph between them, even an empty one, or a content control around either keeps them apart.
// Office JS's body.tables lists Word's tables (phase 0, all 36 of docx4j's probes), so the content API reads a run of such
// tables as one `Table` (D1 (b)). The text model, the tracked-change listing, the inspector and the goldens read w:tbl
// elements, as docx4j's model does: docx4j applies R3 only in its PDF and HTML output.
//
// This ports the decision, not docx4j's join, which rewrites a copy of the document for drawing.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type * as mce from '@docx4j/generated-objects-ts/modules/org_docx4j_mce';
import { type Element, type Located, typeNameOf, selectedBranchOf, childrenOf, rowsOf, cellsOf, ALTERNATE_CONTENT, BRANCH_TYPES } from './tree.mjs';
import type { PropertyResolver } from '../properties/PropertyResolver.mjs';
import { type CellContext, type TableContext, enclosingCellOf } from '../properties/table.mjs';

const TBL = 'org_docx4j_wml.Tbl';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** What keeps two touching tables apart (R3's clauses), docx4j's `apartBecause` strings. */
export type TablesApart = 'tblStyle' | 'tblpPr' | 'bidiVisual' | 'tblLayout' | 'tblPrChange';

/**
 * The first property that keeps two touching `w:tbl` elements apart, `a` before `b`, or undefined where Word joins them
 * (docx4j `TouchingTables.apartBecause`, clause for clause; CR-098 §2):
 * - `tblStyle`: their table styles differ, a table naming none taking `defaultTableStyleId` (Word reads a table naming the
 *   default table style as one naming none: td-03);
 * - `tblpPr`: one floats and the other not, or they float at different positions (every attribute compared, docx4j's
 *   `sameFloat`);
 * - `bidiVisual`: one is right to left and the other not;
 * - `tblLayout`: their effective layouts differ ({@link layoutOf});
 * - `tblPrChange`: each carries a `w:tblPrChange` that Word keeps on open ({@link keptTablePropertiesChange}).
 *
 * Widths, alignment, indentation, borders, cell margins and spacing, shading, `w:tblLook`, the caption and description, the
 * overlap, the band sizes and header rows never keep tables apart. Each decision is between neighbours as the document has
 * them: in A, B, C, B's own properties decide whether C joins.
 */
export function apartBecause(a: wml.Tbl, b: wml.Tbl, defaultTableStyleId: string | undefined): TablesApart | undefined {
  const pa = a.tblPr as wml.TblPr | undefined;
  const pb = b.tblPr as wml.TblPr | undefined;
  if (styleIdOf(pa, defaultTableStyleId) !== styleIdOf(pb, defaultTableStyleId)) return 'tblStyle';
  if (!sameFloat(pa?.tblpPr, pb?.tblpPr)) return 'tblpPr';
  if (isOn(pa?.bidiVisual) !== isOn(pb?.bidiVisual)) return 'bidiVisual';
  if (layoutOf(a) !== layoutOf(b)) return 'tblLayout';
  if (keptTablePropertiesChange(a) !== undefined && keptTablePropertiesChange(b) !== undefined) return 'tblPrChange';
  return undefined;
}

function styleIdOf(p: wml.CTTblPrBase | undefined, defaultTableStyleId: string | undefined): string | undefined {
  const val = p?.tblStyle?.val;
  return val !== undefined && val !== '' ? val : defaultTableStyleId;
}

const FLOAT_KEYS = ['leftFromText', 'rightFromText', 'topFromText', 'bottomFromText', 'vertAnchor', 'horzAnchor',
  'tblpXSpec', 'tblpX', 'tblpYSpec', 'tblpY'] as const;

function sameFloat(a: wml.CTTblPPr | undefined, b: wml.CTTblPPr | undefined): boolean {
  if (a === undefined || b === undefined) return a === b;
  return FLOAT_KEYS.every((k) => a[k] === b[k]);
}

function isOn(b: wml.BooleanDefaultTrue | undefined): boolean {
  return b !== undefined && b !== null && b.val !== false;
}

/**
 * The `w:tblPrChange` Word keeps on open, or undefined: Word drops one from a table that carries fewer than two of the
 * tracked changes a compare writes with it, of its grid (`w:tblGridChange`), of a row (`w:trPrChange`) and of a cell
 * (`w:tcPrChange`), whatever its layouts (docx4j `dropsLoneChange` since `3d34a104c`, CR-098 §2.3 "Corrected 2026-12-22";
 * gold-w24, gold-w19's tracked-old and tracked-deleted, phase 0b's tt-b12 and the delete round's td-07). Read, not
 * dropped: the file keeps it, and Word's own save is what drops it.
 */
export function keptTablePropertiesChange(tbl: wml.Tbl): wml.CTTblPrChange | undefined {
  const change = (tbl.tblPr as wml.TblPr | undefined)?.tblPrChange;
  if (change === undefined || change === null) return undefined;
  return structureChanges(tbl) >= 2 ? change : undefined;
}

/** How many of the three a table carries: a tracked change of its grid, of one of its rows, of one of its cells. */
function structureChanges(tbl: wml.Tbl): number {
  const grid = tbl.tblGrid?.tblGridChange !== undefined && tbl.tblGrid?.tblGridChange !== null;
  let row = false;
  let cell = false;
  for (const r of rowsOf(tbl, 'every')) {
    if (r.element.value.trPr?.trPrChange) row = true;
    for (const c of cellsOf(r.element.value, 'every')) if ((c.element.value.tcPr as wml.TcPr | undefined)?.tcPrChange) cell = true;
  }
  return (grid ? 1 : 0) + (row ? 1 : 0) + (cell ? 1 : 0);
}

/**
 * A table's layout as Word reads it for R3: its own `w:tblLayout`, else, where it states none, the old one of the
 * `w:tblPrChange` Word keeps (docx4j `layout` after `dropsLoneChange`). Word's row-level split of such a table, where its
 * rows read two layouts, isn't followed here (D8): a `Table` spans whole `w:tbl` elements.
 */
export function layoutOf(tbl: wml.Tbl): 'fixed' | 'autofit' {
  let layout = (tbl.tblPr as wml.TblPr | undefined)?.tblLayout;
  if (layout === undefined || layout === null) layout = keptTablePropertiesChange(tbl)?.tblPr?.tblLayout;
  return layout?.type === 'fixed' ? 'fixed' : 'autofit';
}

/** True for a block-level `w:bookmarkStart` or `w:bookmarkEnd`, the only markup that may stand between touching tables. */
export function isBookmark(element: Element): boolean {
  const name = (element as { name?: { namespaceURI?: string; localPart?: string } }).name;
  return name !== undefined && (name.namespaceURI === undefined || name.namespaceURI === W_NS)
    && (name.localPart === 'bookmarkStart' || name.localPart === 'bookmarkEnd');
}

/**
 * The runs of touching tables in a block list, as a reader sees the list: each a `w:tbl` and the tables after it that R3
 * joins, in order (a run of one is a table alone). A kept block-level `mc:AlternateContent` reads as its selected branch's
 * blocks (CR-013), so a table in a branch joins a table beside the element, as it does once Word resolves the branch on
 * open; each part's `container` is the list holding it. Only bookmarks may stand between; any other markup keeps tables
 * apart, as in docx4j. A content control or custom XML block is a list of its own, not entered here.
 */
export function tableRunsOf(items: readonly Element[], defaultTableStyleId: string | undefined): Located<wml.Tbl>[][] {
  const runs: Located<wml.Tbl>[][] = [];
  let run: Located<wml.Tbl>[] | undefined;
  for (const block of readerBlocks(items as Element[])) {
    if (typeNameOf(block.element) === TBL) {
      const part = block as Located<wml.Tbl>;
      const last = run?.[run.length - 1];
      if (run && last && apartBecause(last.element.value, part.element.value, defaultTableStyleId) === undefined) run.push(part);
      else runs.push(run = [part]);
    } else if (!isBookmark(block.element)) {
      run = undefined;
    }
  }
  return runs;
}

/**
 * The run holding a given `w:tbl`: the table and its neighbours that R3 joins to it, in order, found by walking the
 * reader's blocks both ways from where it stands, out of and into kept `mc:AlternateContent` branches (nothing is cached,
 * as everywhere in the content API). A table no reader sees (in a branch other than the selected one), or one not in
 * `container`, is a run of its own.
 */
export function tableRunOf(element: Element<wml.Tbl>, container: Element[], defaultTableStyleId: string | undefined): Located<wml.Tbl>[] {
  const self: Located<wml.Tbl> = { element, container };
  const path = pathTo(element, container);
  if (path === undefined) return [self];
  const before: Located<wml.Tbl>[] = [];
  let first = element.value;
  for (const block of walk(path, -1)) {
    if (isBookmark(block.element)) continue;
    if (typeNameOf(block.element) !== TBL) break;
    const tbl = block.element.value as wml.Tbl;
    if (apartBecause(tbl, first, defaultTableStyleId) !== undefined) break;
    before.unshift(block as Located<wml.Tbl>);
    first = tbl;
  }
  const after: Located<wml.Tbl>[] = [];
  let last = element.value;
  for (const block of walk(path, 1)) {
    if (isBookmark(block.element)) continue;
    if (typeNameOf(block.element) !== TBL) break;
    const tbl = block.element.value as wml.Tbl;
    if (apartBecause(last, tbl, defaultTableStyleId) !== undefined) break;
    after.push(block as Located<wml.Tbl>);
    last = tbl;
  }
  return [...before, self, ...after];
}

/** A list and an index in it: one level of a position among a reader's blocks. */
interface Frame { list: Element[]; k: number }

/**
 * Where an element stands among a reader's blocks: the frames from the list a reader walks (a body, a cell, a control's
 * content) down through the selected branches of kept `mc:AlternateContent` elements to the element's own list. Undefined
 * where the element isn't in `container`, or is in a branch no reader takes.
 */
function pathTo(element: Element, container: Element[]): Frame[] | undefined {
  const k = container.indexOf(element);
  if (k < 0) return undefined;
  const frames: Frame[] = [{ list: container, k }];
  let owner = (element.value as { PARENT?: object } | undefined)?.PARENT;
  for (let guard = 0; owner && guard < 64; guard++) {
    const tn = (owner as { TYPE_NAME?: string }).TYPE_NAME;
    if (tn === undefined || !BRANCH_TYPES.has(tn)) break;
    const ac = (owner as { PARENT?: object }).PARENT as mce.AlternateContent | undefined;
    if (!ac || selectedBranchOf(ac) !== (owner as { any?: Element[] }).any) return frames.length === 1 ? undefined : frames;
    const acOwner = (ac as { PARENT?: object }).PARENT;
    const list = acOwner ? childrenOf(acOwner) : undefined;
    const at = list ? list.findIndex((e) => e.value === ac) : -1;
    if (!list || at < 0) break;
    frames.unshift({ list, k: at });
    owner = acOwner;
  }
  return frames;
}

/**
 * The blocks a reader sees after (`step` 1) or before (`step` -1) a position, nearest first: a kept `mc:AlternateContent`
 * entered at its selected branch, and left at its end.
 */
function* walk(path: readonly Frame[], step: 1 | -1): Generator<Located> {
  const stack = path.map((f) => ({ ...f }));
  while (stack.length > 0) {
    const top = stack[stack.length - 1]!;
    top.k += step;
    if (top.k < 0 || top.k >= top.list.length) { stack.pop(); continue; }
    const element = top.list[top.k]!;
    if (typeNameOf(element) === ALTERNATE_CONTENT) {
      const branch = selectedBranchOf(element.value as mce.AlternateContent);
      if (branch && branch.length > 0) stack.push({ list: branch, k: step === 1 ? -1 : branch.length });
      continue;
    }
    yield { element, container: top.list };
  }
}

/** A block list's blocks as a reader sees them, in order: each kept `mc:AlternateContent` read as its selected branch. */
export function* readerBlocks(items: Element[]): Generator<Located> {
  for (const element of items) {
    if (typeNameOf(element) === ALTERNATE_CONTENT) {
      const branch = selectedBranchOf(element.value as mce.AlternateContent);
      if (branch) yield* readerBlocks(branch);
    } else {
      yield { element, container: items };
    }
  }
}

/** A package as the rule reads it: its resolver where built, else its styles part. */
interface StylesHolder {
  propertyResolverOrUndefined?: { getTableStyleIdOf(tblPr: undefined): string | undefined };
  mainDocumentPart?: {
    styleDefinitionsPart?: { isUnmarshalled: boolean; contents: wml.Styles };
    notedDefaultTableStyleId?: string;
  };
}

/**
 * The id of the package's default table style (the `w:style` of type table with `w:default`), which a table naming no
 * style takes for R3, in every load state (CR-038 section 7.1, td-03): the `PropertyResolver`'s where it is built, else
 * the styles part's live contents where it is unmarshalled, else the id the main document part noted when it was
 * unmarshalled (`MainDocumentPart.getContents`). Undefined without a package, or where the package has none.
 */
export function defaultTableStyleIdOf(pkg: unknown): string | undefined {
  const holder = pkg as StylesHolder | undefined;
  if (holder === undefined || holder === null) return undefined;
  const resolver = holder.propertyResolverOrUndefined;
  if (resolver) return resolver.getTableStyleIdOf(undefined);
  const styles = holder.mainDocumentPart?.styleDefinitionsPart;
  if (styles?.isUnmarshalled) return defaultTableStyleIn(styles.contents);
  return holder.mainDocumentPart?.notedDefaultTableStyleId;
}

/** The first table style a styles part marks `w:default`, as the `PropertyResolver` takes it. */
export function defaultTableStyleIn(styles: wml.Styles | undefined): string | undefined {
  for (const style of styles?.style ?? []) {
    if (style._default === true && style.styleId !== undefined && style.type === 'table') return style.styleId;
  }
  return undefined;
}

/**
 * The `w:tbl` elements of the table Word reads a `w:tbl` as part of, from its `PARENT` links: its run, or the table
 * alone where those links aren't there.
 */
export function tablePartsOf(tbl: wml.Tbl, pkg: unknown): wml.Tbl[] {
  const owner = (tbl as { PARENT?: object }).PARENT;
  const container = owner ? childrenOf(owner) : undefined;
  const element = container?.find((e) => e.value === tbl) as Element<wml.Tbl> | undefined;
  if (!container || !element) return [tbl];
  return tableRunOf(element, container, defaultTableStyleIdOf(pkg)).map((part) => part.element.value);
}

/** The context the content API reads a `w:tbl`'s cells in: over the table Word joins it into (CR-038 D7). */
export function joinedTableContextOf(resolver: PropertyResolver, tbl: wml.Tbl, pkg: unknown): TableContext {
  return resolver.tableContextOver(tablePartsOf(tbl, pkg));
}

/**
 * A paragraph's `CellContext` as the content API reads it (`Paragraph.cellContext`): `PropertyResolver.cellContextOf`'s,
 * its table's context taken over the table Word joins it into, so a row in B is B's in the joined table's first row,
 * last row and bands (CR-038 D7, phase 0b's tt-b01 to tt-b04).
 */
export function cellContextIn(resolver: PropertyResolver, p: wml.P, pkg: unknown): CellContext | undefined {
  const found = enclosingCellOf(p);
  return found === undefined ? undefined : joinedTableContextOf(resolver, found.tbl, pkg).forParagraph(found.tr, found.tc, p.pPr);
}
