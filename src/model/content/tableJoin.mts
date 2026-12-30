// CR-038 section 7.11: the editor's helpers (D13 to D15). The editor projects each w:tbl to a table of its own and writes
// each back as one w:tbl, so it joins and splits tables itself; these write what Word writes, from the object tree alone.
//
// - joinTables (D13): two touching tables R3 joins, as one w:tbl, as Word's save writes them (phase 0's 26 joined pairs);
// - splitTable, splitTableAt (D14): a table split above a row, as Word's Split Table writes it (round core-ts-table-split);
// - deleteParagraphBetweenTables (D15): the paragraph between two tables deleted as Word deletes it (the delete round):
//   where R3 joins them they join, else they're left touching; tracked, the paragraph's mark is deleted.
//
// This package's own Paragraph.delete leaves two w:tbl elements that read as one (D4 (a)); nothing here is called by the
// content API. Needing only the tree, they would belong in the objects package by the dividing rule; they're proposed here,
// beside the rule and tableColumns.mts's grid arithmetic (section 7.11).
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import * as el from '@docx4j/generated-objects-ts/el/org_docx4j_wml';
import { deepCopy } from '@docx4j/generated-objects-ts';
import { Docx4JException } from '../../opc/exceptions.mjs';
import { type Element, typeNameOf, linkParents, rowsOf, cellsOf, cellLayoutsOf, childrenOf, paragraphOf } from './tree.mjs';
import { cellMarginLeft, cellMarginRight } from '../cellMargins.mjs';
import { apartBecause, isBookmark, layoutOf, defaultTableStyleIn } from './touchingTables.mjs';

const TBL = 'org_docx4j_wml.Tbl';
const TR = 'org_docx4j_wml.Tr';
const P = 'org_docx4j_wml.P';

/** What a tracked split or delete needs: a `ChangeTracker` has both. */
export interface ParagraphMarkTracker {
  /** `w:pPr/w:rPr/w:ins`: the paragraph mark is an insertion. */
  markParagraphInserted(p: wml.P): void;
  /** `w:pPr/w:rPr/w:del`: the paragraph mark is deleted. */
  markParagraphDeleted(p: wml.P): void;
}

export interface TableJoinOptions {
  /**
   * The styles part's contents, for B's borders, cell margins, cell spacing and shading where A states one directly and B
   * none: B's then come from their table style (docx4j's `exceptions`). Without it, Word's defaults stand in.
   */
  styles?: wml.Styles;
  /** What stood between the tables (bookmarks): put at the start of B's first paragraph, where a link to it still lands. */
  between?: Element[];
}

// ------------------------------------------------------------------ the grid

/** A row and the cells of each of its readings (`cellLayoutsOf`: a cell-level `mc:AlternateContent`'s branches). */
interface GridRow {
  tr: wml.Tr;
  layouts: wml.Tc[][];
  gridBefore: number;
}

function gridRowsOf(tbl: wml.Tbl): GridRow[] {
  return rowsOf(tbl, 'every').map((r) => ({
    tr: r.element.value,
    layouts: cellLayoutsOf(r.element.value).map((layout) => layout.map((c) => c.element.value)),
    gridBefore: rowGridValue(r.element.value, 'gridBefore'),
  }));
}

type TrPrItem = Element<{ val?: number | string; w?: number; type?: string }>;

function trPrItems(tr: wml.Tr): TrPrItem[] | undefined {
  return tr.trPr?.cnfStyleOrDivIdOrGridBefore as TrPrItem[] | undefined;
}

function rowGridValue(tr: wml.Tr, name: 'gridBefore' | 'gridAfter'): number {
  const item = trPrItems(tr)?.find((i) => i.name?.localPart === name);
  const val = Number(item?.value?.val ?? 0);
  return Number.isFinite(val) && val > 0 ? Math.trunc(val) : 0;
}

function spanOf(tc: wml.Tc): number {
  const val = Number(tc.tcPr?.gridSpan?.val ?? 1);
  return Number.isFinite(val) && val > 1 ? Math.trunc(val) : 1;
}

function setSpan(tc: wml.Tc, span: number): void {
  if (span <= 1) { if (tc.tcPr) delete tc.tcPr.gridSpan; return; }
  (tc.tcPr ??= {}).gridSpan = { val: span };
}

function gridOf(tbl: wml.Tbl): number[] {
  return (tbl.tblGrid?.gridCol ?? []).map((col) => Number(col.w ?? 0));
}

function setGridOf(tbl: wml.Tbl, widths: number[]): void {
  const grid = (tbl.tblGrid ??= {} as wml.TblGrid);
  grid.gridCol = widths.map((w) => ({ w }));
}

function boundaries(x: number, grid: number[]): number[] {
  const out = [x];
  for (const w of grid) out.push(out[out.length - 1]! + w);
  return out;
}

const dxa = (w: number): wml.TblWidth => ({ w, type: 'dxa' });

/**
 * A row's `w:gridBefore`, `w:gridAfter`, `w:wBefore` and `w:wAfter`, written where they aren't 0 and the old ones gone, after
 * any `w:cnfStyle` and `w:divId`, as Word writes them (phase 0's tt-r-width and tt-r-ind: `w:gridBefore` with no
 * `w:wBefore` where the row starts later only by its table's place).
 */
function setRowGrid(tr: wml.Tr, gridBefore: number, wBefore: number, gridAfter: number, wAfter: number): void {
  const old = trPrItems(tr);
  if (!old && gridBefore === 0 && gridAfter === 0) return;
  const items = (old ?? []).filter((i) => !['gridBefore', 'gridAfter', 'wBefore', 'wAfter'].includes(i.name?.localPart ?? ''));
  let at = items.findIndex((i) => !['cnfStyle', 'divId'].includes(i.name?.localPart ?? ''));
  if (at < 0) at = items.length;
  const added: TrPrItem[] = [];
  if (gridBefore > 0) added.push(el.gridBefore({ val: gridBefore }) as TrPrItem);
  if (gridAfter > 0) added.push(el.gridAfter({ val: gridAfter }) as TrPrItem);
  if (gridBefore > 0 && wBefore > 0) added.push(el.wBefore(dxa(wBefore)) as TrPrItem);
  if (gridAfter > 0) added.push(el.wAfter(dxa(wAfter)) as TrPrItem);
  items.splice(at, 0, ...added);
  const trPr = (tr.trPr ??= {});
  trPr.cnfStyleOrDivIdOrGridBefore = items as never;
}

/**
 * Each row's cells re-spanned onto `union`, a grid holding every boundary of `own` (the row's table's), with
 * `w:gridBefore` and `w:gridAfter` (and `w:wAfter`, the overhang) where the row starts or ends inside it (docx4j `respan`).
 */
function respan(rows: GridRow[], own: number[], union: number[]): void {
  const last = union.length - 1;
  const at = (x: number): number => union.indexOf(x);
  for (const row of rows) {
    row.layouts.forEach((cells, n) => {
      if (cells.length === 0) return;
      let col = row.gridBefore;
      const before = at(own[col]!);
      for (const tc of cells) {
        const s = spanOf(tc);
        setSpan(tc, Math.max(1, at(own[col + s]!) - at(own[col]!)));
        col += s;
      }
      // every reading spans the same columns; the first writes the row's
      if (n === 0) setRowGrid(row.tr, before, own[row.gridBefore]! - own[0]!, last - at(own[col]!), union[last]! - own[col]!);
    });
  }
}

/** Whether every row's every reading fits the grid: its `w:gridBefore` and spans within its columns. */
function fits(rows: GridRow[], columns: number): boolean {
  return rows.every((row) => row.layouts.every((cells) => row.gridBefore + cells.reduce((n, tc) => n + spanOf(tc), 0) <= columns));
}

function indentOf(pr: wml.CTTblPrBase | undefined): number {
  const ind = pr?.tblInd;
  if (!ind || ind.w === undefined) return 0;
  return ind.type === undefined || ind.type === 'dxa' ? Number(ind.w) : 0;
}

// ------------------------------------------------------------------ B's own properties

/** Two property values as the XML they write: equal where both are absent, or alike member for member. */
function differs(a: unknown, b: unknown): boolean {
  if (a === undefined || a === null || b === undefined || b === null) return (a ?? undefined) !== (b ?? undefined);
  return canonical(a) !== canonical(b);
}

function canonical(v: unknown): string {
  if (v === null || typeof v !== 'object') return JSON.stringify(v);
  if (Array.isArray(v)) return `[${v.map(canonical).join(',')}]`;
  const entries = Object.entries(v as Record<string, unknown>).filter(([k, x]) => k !== 'PARENT' && k !== 'TYPE_NAME' && x !== undefined)
    .sort(([x], [y]) => (x < y ? -1 : x > y ? 1 : 0));
  return `{${entries.map(([k, x]) => `${JSON.stringify(k)}:${canonical(x)}`).join(',')}}`;
}

type StyleTblPrMember = 'tblBorders' | 'tblCellMar' | 'tblCellSpacing' | 'shd';

/** A table property from a table style or the styles it is based on (docx4j `styleTblPr`). */
function styleTblPr(styles: wml.Styles | undefined, styleId: string | undefined, name: StyleTblPrMember): unknown {
  const seen = new Set<string>();
  for (let id = styleId; id !== undefined && !seen.has(id);) {
    seen.add(id);
    const style = styles?.style?.find((s) => s.styleId === id);
    if (!style) return undefined;
    const value = (style.tblPr as Record<string, unknown> | undefined)?.[name];
    if (value !== undefined) return value;
    id = style.basedOn?.val;
  }
  return undefined;
}

const SIDES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const;
const MARGINS = [['top', 0], ['left', 108], ['bottom', 0], ['right', 108]] as const;

/** B's borders, side by side: its own where it states one, else (where A states that side) its style's, or none (docx4j `bordersFor`). */
function bordersFor(own: wml.TblBorders | undefined, a: wml.TblBorders | undefined, fromStyle: wml.TblBorders | undefined): wml.TblBorders {
  const out: Record<string, unknown> = {};
  for (const side of SIDES) {
    const value = own?.[side] ?? (a?.[side] === undefined ? undefined : fromStyle?.[side] ?? { val: 'none', sz: 0, space: 0, color: 'auto' });
    if (value !== undefined) out[side] = value;
  }
  return out as wml.TblBorders;
}

/** B's cell margins, side by side as its borders; Word's defaults (0, 108, 0, 108) under the style's (docx4j `marginsFor`). */
function marginsFor(own: wml.CTTblCellMar | undefined, a: wml.CTTblCellMar | undefined, fromStyle: wml.CTTblCellMar | undefined): wml.CTTblCellMar {
  const out: Record<string, unknown> = {};
  const at = (m: wml.CTTblCellMar | undefined, side: (typeof MARGINS)[number][0]): wml.TblWidth | undefined => (
    side === 'left' ? cellMarginLeft(m) : side === 'right' ? cellMarginRight(m) : m?.[side]
  );
  for (const [side, dflt] of MARGINS) {
    const value = at(own, side) ?? (at(a, side) === undefined ? undefined : at(fromStyle, side) ?? dxa(dflt));
    if (value !== undefined) out[side] = value;
  }
  return out as wml.CTTblCellMar;
}

/**
 * What B's `w:tblPr` states differently from A's, on each of B's rows as Word's save writes it (phase 0's tt-r-borders,
 * -cellmar, -jc, -jc-narrow, -look, -look-styled, -shd and -spacing): borders, cell margins, cell spacing, look,
 * alignment and shading as a `w:tblPrEx` (a row's own exception kept), the alignment and spacing in its `w:trPr` too.
 * Widths and indentation aren't carried: the grid holds them.
 */
function exceptions(pa: wml.TblPr, pb: wml.TblPr, rowsB: GridRow[], styles: wml.Styles | undefined): void {
  const style = pb.tblStyle?.val || defaultTableStyleIn(styles);
  const borders = differs(pa.tblBorders, pb.tblBorders)
    ? bordersFor(pb.tblBorders, pa.tblBorders, styleTblPr(styles, style, 'tblBorders') as wml.TblBorders | undefined) : undefined;
  const margins = differs(pa.tblCellMar, pb.tblCellMar)
    ? marginsFor(pb.tblCellMar, pa.tblCellMar, styleTblPr(styles, style, 'tblCellMar') as wml.CTTblCellMar | undefined) : undefined;
  const spacing = differs(pa.tblCellSpacing, pb.tblCellSpacing)
    ? pb.tblCellSpacing ?? (styleTblPr(styles, style, 'tblCellSpacing') as wml.TblWidth | undefined) ?? dxa(0) : undefined;
  const look = differs(pa.tblLook, pb.tblLook) ? pb.tblLook : undefined;
  const jc = differs(pa.jc, pb.jc) ? pb.jc : undefined;
  const shd = differs(pa.shd, pb.shd)
    ? pb.shd ?? (styleTblPr(styles, style, 'shd') as wml.CTShd | undefined) ?? { val: 'clear', color: 'auto', fill: 'auto' } as wml.CTShd : undefined;
  if (!borders && !margins && !spacing && !look && !jc && !shd) return;
  for (const row of rowsB) {
    const ex = (row.tr.tblPrEx ??= {});
    if (jc && !ex.jc) ex.jc = deepCopy(jc);
    if (spacing && !ex.tblCellSpacing) ex.tblCellSpacing = deepCopy(spacing);
    if (borders && !ex.tblBorders) ex.tblBorders = deepCopy(borders);
    if (shd && !ex.shd) ex.shd = deepCopy(shd);
    if (margins && !ex.tblCellMar) ex.tblCellMar = deepCopy(margins);
    if (look && !ex.tblLook) ex.tblLook = deepCopy(look);
    // Word's save writes a row's alignment and spacing in its w:trPr as well (tt-r-jc, tt-r-spacing)
    const items = trPrItems(row.tr) ?? [];
    const has = (name: string): boolean => items.some((i) => i.name?.localPart === name);
    const extra: TrPrItem[] = [];
    if (spacing && !has('tblCellSpacing')) extra.push(el.tblCellSpacing(deepCopy(spacing)) as TrPrItem);
    if (jc && !has('jc')) extra.push(el.jc(deepCopy(jc)) as TrPrItem);
    if (extra.length > 0) (row.tr.trPr ??= {}).cnfStyleOrDivIdOrGridBefore = [...items, ...extra] as never;
  }
}

// ------------------------------------------------------------------ the join (D13)

/**
 * Two touching tables as the one `w:tbl` Word's save writes where R3 joins them (CR-038 D13, section 7.11; phase 0's 26
 * joined pairs): A's `w:tblPr`, with B's caption and description where A has none; one grid holding every column edge of
 * both, B's at its indentation from A's where both are fixed (as docx4j's join places it), each row's cells re-spanned
 * onto it, with `w:gridBefore` where a row starts later and `w:gridAfter` and `w:wAfter` where it ends sooner; B's rows
 * after A's, each with B's differing table properties as a `w:tblPrEx` (`exceptions`); a row's own properties, header rows
 * included, as they were. B's own `w:tblPrChange` and `w:tblGridChange` aren't kept (R3 joins two tables only where one
 * of them, at most, carries a change Word keeps).
 *
 * New objects, `a` and `b` untouched; the caller decides that R3 joins them (`apartBecause`) and puts the result where
 * they stood. Undefined where they can't be put on one grid: a table with no grid, or a row that doesn't fit its own.
 */
export function joinTables(a: wml.Tbl, b: wml.Tbl, options: TableJoinOptions = {}): Element<wml.Tbl> | undefined {
  const A = deepCopy(a);
  const B = deepCopy(b);
  const ga = gridOf(A);
  const gb = gridOf(B);
  if (ga.length === 0 || gb.length === 0) return undefined;
  const rowsA = gridRowsOf(A);
  const rowsB = gridRowsOf(B);
  if (!fits(rowsA, ga.length) || !fits(rowsB, gb.length)) return undefined;
  const pa = (A.tblPr ??= {} as wml.TblPr);
  const pb = (B.tblPr ?? {}) as wml.TblPr;

  // B's columns at its indentation from A's where both are fixed (tt-r-ind: Word's save gives B's rows w:gridBefore and
  // A's w:gridAfter with w:wAfter the overhang), else from A's left edge
  const offset = layoutOf(A) === 'fixed' && layoutOf(B) === 'fixed' ? Math.max(0, indentOf(pb) - indentOf(pa)) : 0;
  const ba = boundaries(0, ga);
  const bb = boundaries(offset, gb);
  const union = [...new Set([...ba, ...bb])].sort((x, y) => x - y);
  respan(rowsA, ba, union);
  respan(rowsB, bb, union);
  setGridOf(A, union.slice(1).map((x, i) => x - union[i]!));

  exceptions(pa, pb, rowsB, options.styles);
  if (pa.tblCaption === undefined && pb.tblCaption !== undefined) pa.tblCaption = pb.tblCaption;
  if (pa.tblDescription === undefined && pb.tblDescription !== undefined) pa.tblDescription = pb.tblDescription;

  const between = (options.between ?? []).map((item) => deepCopy(item));
  const first = firstParagraphOf(B);
  if (first) (first.content ??= []).unshift(...(between as never[]));
  const content = (A.content ??= []) as Element[];
  if (!first) content.push(...between);
  content.push(...((B.content ?? []) as Element[]));
  const element = el.tbl(A) as Element<wml.Tbl>;
  linkParents(element, undefined);
  return element;
}

function firstParagraphOf(tbl: wml.Tbl): wml.P | undefined {
  for (const row of rowsOf(tbl, 'read')) {
    for (const cell of cellsOf(row.element.value, 'read')) {
      const p = (childrenOf(cell.element.value) ?? []).find((item) => typeNameOf(item) === P);
      if (p) return p.value as wml.P;
    }
  }
  return undefined;
}

// ------------------------------------------------------------------ the split (D14)

export interface TableSplit {
  /** The rows above the split; undefined where the split is above the first row, which leaves the table one. */
  first: Element<wml.Tbl> | undefined;
  /** The paragraph Word puts between: a plain `<w:p/>`, its mark tracked as inserted where tracking is on. */
  between: Element<wml.P>;
  /** The rows from the split on. */
  second: Element<wml.Tbl>;
}

/** The `w:tblPrEx` members a split merges into the second table's `w:tblPr`. */
const EX_MEMBERS = ['tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook', 'tblCaption'] as const;

/**
 * A table split above a row, as Word's Split Table writes it (CR-038 D14, section 7.11; round core-ts-table-split, both
 * of Word's calls alike): a plain `<w:p/>` between the halves, holding nothing of the row; the second half takes the
 * first's whole `w:tblPr` with the first row's `w:tblPrEx` merged in, and its rows keep none (s11, s12); each half's grid
 * is its own cells' (`regrid`: s06, s13); a vertical merge across the split ends there (s07); the header row stays in the
 * first half, and the second doesn't repeat it (s05). Tracked, only the paragraph's mark is an insertion, the tables'
 * properties changing unrecorded (s01, s11), so Reject All joins them again. Above the first row (s03), the paragraph goes
 * above the table, which stays one.
 *
 * `rowIndex` counts the rows directly in the table, a row-level content control or `mc:AlternateContent` refused.
 * New objects, `tbl` untouched.
 */
export function splitTable(tbl: wml.Tbl, rowIndex: number, options: { tracker?: ParagraphMarkTracker } = {}): TableSplit {
  const copy = deepCopy(tbl);
  const content = (copy.content ?? []) as Element[];
  const rowAt = rowStart(copy, rowIndex);
  const p = paragraphOf([]) as Element<wml.P>;
  if (options.tracker) options.tracker.markParagraphInserted(p.value);
  linkParents(p, undefined);
  if (rowAt === 0) {
    const second = el.tbl(copy) as Element<wml.Tbl>;
    linkParents(second, undefined);
    return { first: undefined, between: p, second };
  }
  const firstTbl: wml.Tbl = { ...copy, content: content.slice(0, rowAt) as never };
  const secondTbl: wml.Tbl = { ...deepCopy({ tblPr: copy.tblPr, tblGrid: copy.tblGrid } as wml.Tbl), content: content.slice(rowAt) as never };
  delete (firstTbl as { PARENT?: unknown }).PARENT;
  endMergesAtSplit(firstTbl, secondTbl);
  mergeRowExceptions(secondTbl);
  regrid(firstTbl);
  regrid(secondTbl);
  const first = el.tbl(firstTbl) as Element<wml.Tbl>;
  const second = el.tbl(secondTbl) as Element<wml.Tbl>;
  linkParents(first, undefined);
  linkParents(second, undefined);
  return { first, between: p, second };
}

/** The index in the table's content of its row `rowIndex`, a row directly in the table. */
function rowStart(tbl: wml.Tbl, rowIndex: number): number {
  const content = (tbl.content ?? []) as Element[];
  const rows = rowsOf(tbl, 'every');
  if (!Number.isInteger(rowIndex) || rowIndex < 0 || rowIndex >= rows.length) {
    throw new Docx4JException(`No row ${rowIndex} to split the table above (${rows.length} rows)`);
  }
  if (rows.some((row) => row.container !== content)) {
    throw new Docx4JException('A table whose rows are in a row-level content control or mc:AlternateContent is not split here (unmeasured)');
  }
  // the markup before the row (a bookmark) goes with it, as docx4j's split shares it out
  let at = content.indexOf(rows[rowIndex]!.element);
  while (at > 0 && typeNameOf(content[at - 1]!) !== TR) at--;
  return rowIndex === 0 ? 0 : at;
}

/** The second table's `w:tblPr`: the first's, with its first row's `w:tblPrEx` merged in; every row of it then keeps none. */
function mergeRowExceptions(tbl: wml.Tbl): void {
  const rows = rowsOf(tbl, 'every');
  const ex = rows[0]?.element.value.tblPrEx as Record<string, unknown> | undefined;
  const tblPr = (tbl.tblPr ??= {} as wml.TblPr) as Record<string, unknown>;
  if (ex) for (const member of EX_MEMBERS) if (ex[member] !== undefined) tblPr[member] = deepCopy(ex[member]);
  for (const row of rows) delete row.element.value.tblPrEx;
}

/**
 * Each vertical merge across the split ended there (s07): a restart in the first half's last row with nothing below it
 * there loses its `w:vMerge`, and a continuation in the second half's first row becomes a plain cell, or a restart where the
 * merge goes on below it.
 */
function endMergesAtSplit(first: wml.Tbl, second: wml.Tbl): void {
  const columnsOf = (tr: wml.Tr): Map<number, wml.Tc> => {
    const out = new Map<number, wml.Tc>();
    let col = rowGridValue(tr, 'gridBefore');
    for (const cell of cellsOf(tr, 'read')) { out.set(col, cell.element.value); col += spanOf(cell.element.value); }
    return out;
  };
  const isContinuation = (tc: wml.Tc | undefined): boolean => tc?.tcPr?.vMerge !== undefined && tc.tcPr.vMerge.val !== 'restart';
  const firstRows = rowsOf(first, 'every');
  const secondRows = rowsOf(second, 'every');
  const lastRow = firstRows[firstRows.length - 1]?.element.value;
  const top = secondRows[0]?.element.value;
  if (!lastRow || !top) return;
  const below = columnsOf(top);
  for (const [col, tc] of columnsOf(lastRow)) {
    if (tc.tcPr?.vMerge?.val === 'restart' && isContinuation(below.get(col))) delete tc.tcPr.vMerge;
  }
  const next = secondRows[1] ? columnsOf(secondRows[1].element.value) : new Map<number, wml.Tc>();
  for (const [col, tc] of below) {
    if (!isContinuation(tc)) continue;
    if (isContinuation(next.get(col))) tc.tcPr!.vMerge = { val: 'restart' };
    else delete tc.tcPr!.vMerge;
  }
}

/**
 * A half's grid made from its own cells (s06, s13): where every row's cells state widths in twips that fill a table width
 * in twips, the grid is their edges, every row's united, and each cell spans the columns it covers; where they don't, as
 * many equal columns as the half's widest row spans, sharing the table's width. Either way no row starts or ends inside
 * the grid: its `w:gridBefore` and `w:gridAfter` go. A table width not in twips leaves the grid as it is (unmeasured).
 */
function regrid(tbl: wml.Tbl): void {
  const tblW = tbl.tblPr?.tblW;
  const width = tblW?.type === 'dxa' ? Number(tblW.w ?? 0) : 0;
  if (width <= 0) return;
  const rows = gridRowsOf(tbl);
  if (rows.length === 0) return;
  const widthsOf = (cells: wml.Tc[]): number[] | undefined => {
    const out: number[] = [];
    for (const tc of cells) {
      const w = tc.tcPr?.tcW;
      if (!w || w.type !== 'dxa' || !(Number(w.w) > 0)) return undefined;
      out.push(Number(w.w));
    }
    return out;
  };
  const cellWidths = rows.map((row) => widthsOf(row.layouts[0] ?? []));
  const filled = cellWidths.every((w) => w !== undefined && w.length > 0 && Math.abs(w.reduce((x, y) => x + y, 0) - width) <= 2);
  if (filled) {
    const edges = new Set<number>([0]);
    for (const w of cellWidths) boundaries(0, w!).forEach((x) => edges.add(x));
    const union = [...edges].sort((x, y) => x - y);
    for (const row of rows) {
      row.layouts.forEach((cells) => {
        const own = boundaries(0, widthsOf(cells) ?? []);
        cells.forEach((tc, i) => setSpan(tc, Math.max(1, union.indexOf(own[i + 1]!) - union.indexOf(own[i]!))));
      });
      setRowGrid(row.tr, 0, 0, 0, 0);
    }
    setGridOf(tbl, union.slice(1).map((x, i) => x - union[i]!));
    return;
  }
  const columns = Math.max(1, ...rows.map((row) => (row.layouts[0] ?? []).reduce((n, tc) => n + spanOf(tc), 0)));
  const each = Math.floor(width / columns);
  setGridOf(tbl, Array.from({ length: columns }, (_, i) => (i === columns - 1 ? width - each * (columns - 1) : each)));
  for (const row of rows) setRowGrid(row.tr, 0, 0, 0, 0);
}

/**
 * Splits the table `element` in `container` above a row, in place, as Word's Split Table does (`splitTable`): the element
 * is replaced by the first half, the paragraph and the second half, or, above the first row, the paragraph is put before
 * it. Returns the three; `first` undefined in that case. In a cell or a content control the paragraph stands there too
 * (s09, s10).
 */
export function splitTableAt(element: Element<wml.Tbl>, container: Element[], rowIndex: number, options: { tracker?: ParagraphMarkTracker } = {}): TableSplit {
  const index = container.indexOf(element);
  if (index < 0) throw new Docx4JException('The table is not in this container');
  const split = splitTable(element.value, rowIndex, options);
  const owner = (element.value as { PARENT?: object }).PARENT;
  const blocks = split.first ? [split.first, split.between, split.second] : [split.between, split.second];
  container.splice(index, 1, ...(blocks as Element[]));
  for (const block of blocks) linkParents(block, owner);
  return split;
}

// ------------------------------------------------------------------ the delete (D15)

/** What `deleteParagraphBetweenTables` did. */
export type BetweenTablesDeletion = 'joined' | 'touching' | 'marked';

export interface BetweenTablesOptions extends TableJoinOptions {
  /** The default table style's id, which a table naming no style takes for R3; else the one `styles` marks. */
  defaultTableStyleId?: string;
  /** Where tracking is on: the paragraph's mark is marked deleted, and the tables stay apart until it's accepted. */
  tracker?: ParagraphMarkTracker;
}

/**
 * Deletes the paragraph at `index` in `container`, which stands between two tables, as Word deletes it (CR-038 D15,
 * section 7.12; the delete round core-ts-touching-tables-delete): where R3 joins the tables either side, they join, written
 * as one `w:tbl` in Word's save form (`joinTables`; td-01, td-03); where it keeps them apart (their style, layout, float
 * or direction), the paragraph goes and they're left touching, each as it was (td-02, td-04 to td-06); tracked, the
 * paragraph stays, its mark deleted, and the tables stay apart while it does (td-08, td-09). Only bookmarks may stand
 * between the paragraph and either table; the bookmarks between the tables go into the joined table (`between`).
 *
 * Returns what it did; `touching` too where the two tables can't be put on one grid (`joinTables`' undefined).
 */
export function deleteParagraphBetweenTables(container: Element[], index: number, options: BetweenTablesOptions = {}): BetweenTablesDeletion {
  const paragraph = container[index];
  if (!paragraph || typeNameOf(paragraph) !== P) throw new Docx4JException(`No paragraph at ${index} in this container`);
  let before = index - 1;
  while (before >= 0 && isBookmark(container[before]!)) before--;
  let after = index + 1;
  while (after < container.length && isBookmark(container[after]!)) after++;
  const a = container[before];
  const b = container[after];
  if (!a || !b || typeNameOf(a) !== TBL || typeNameOf(b) !== TBL) {
    throw new Docx4JException('The paragraph does not stand between two tables');
  }
  if (options.tracker) {
    options.tracker.markParagraphDeleted(paragraph.value as wml.P);
    return 'marked';
  }
  const defaultTableStyleId = options.defaultTableStyleId ?? defaultTableStyleIn(options.styles);
  const owner = (a.value as { PARENT?: object }).PARENT;
  if (apartBecause(a.value as wml.Tbl, b.value as wml.Tbl, defaultTableStyleId) === undefined) {
    const between = container.slice(before + 1, after).filter((item) => item !== paragraph);
    const joined = joinTables(a.value as wml.Tbl, b.value as wml.Tbl, { ...options, between });
    if (joined) {
      container.splice(before, after - before + 1, joined as Element);
      linkParents(joined, owner);
      return 'joined';
    }
  }
  container.splice(index, 1);
  return 'touching';
}
