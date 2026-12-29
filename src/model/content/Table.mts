// CR-002 phase C: Table, TableRow and TableCell, subsets of Office JS's Word.Table and friends
// over w:tbl, w:tr and w:tc. Views, as Paragraph is: the element plus the array holding it,
// nothing cached, PARENT linked on everything inserted.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import * as el from '@docx4j/generated-objects-ts/el/org_docx4j_wml';
import { tr as rowOf } from '@docx4j/generated-objects-ts/builders/wml';
import { Docx4JException } from '../../opc/exceptions.mjs';
import { type Element, type Located, typeNameOf, childrenOf, linkParents, rowsOf, cellsOf, inBranch, assertOutsideBranch } from './tree.mjs';
import type { PropertyResolver } from '../properties/PropertyResolver.mjs';
import type { TableContext } from '../properties/table.mjs';
import { lookOf } from '../properties/tableStyleConditions.mjs';
import { tableRunOf, defaultTableStyleIdOf } from './touchingTables.mjs';
import type { Body } from './Body.mjs';
import { replacedInPlace } from './boundShapes.mjs';
import { builtInOf, idOfBuiltIn, styleNameOf, styleIdOf } from './styles.mjs';
import type { Paragraph } from './Paragraph.mjs';
import type { Range } from './Range.mjs';
import { type ChangeTracker, trackInsertedBlocks } from './tracking.mjs';
import { insertGridColumns, deleteGridColumns, gridRangeOf, gridWidthsOf, textWidthTwips, widthTypeOf, layoutModeOf, type TableLayoutMode } from './tableColumns.mjs';
import { withinWord, WORD_STORAGE } from './wordRange.mjs';
import { assignParaIds } from './paraIds.mjs';
import { ItemNotFound, GeneralException } from './generalException.mjs';
import { shadingColorOf, shadeCell, shadeRow, shadeTable, isContinuation, cellShadingOf, agreed, rowShadings } from './tableShading.mjs';

/** The default table width in twips (A4 with 2.54 cm margins), as the objects package's `tbl` builder uses. */
const DEFAULT_WIDTH = 9026;
const TWIPS_PER_POINT = 20;

/** One `w:tbl` of a table Word joins from several (CR-038 section 7.2): the element and the array holding it. */
export type TableRunPart = Located<wml.Tbl>;

/**
 * A subset of Office JS `Word.Table` over a `w:tbl`, or over the run of touching `w:tbl` elements Word reads as one table
 * (CR-038 D1 (b), rule R3: `touchingTables.mts`), as Office JS's `body.tables` lists it (phase 0, all 36 of docx4j's
 * probes). Rows are read through row-level content controls (an OpenDoPE repeat wraps its `w:tr` in a `w:sdt`), and through
 * the selected branch of a kept row-level `mc:AlternateContent` (CR-013 phase 2), so `rows` is what Word shows. A table,
 * row or cell in a branch is read-only (D4), and so is a write that would reach one.
 *
 * Made from any of its parts' `w:tbl`, it reads its run from where that element stands, so every place that makes one
 * gets Word's table; nothing is cached. `element`, `container`, `tbl` and `index` are the first part's, whose `w:tblPr`
 * Word's joined table takes (CR-098 §2.2); `parts` lists them all. Rows, cells and their indexes count across the parts,
 * while an address still names its own `w:tbl` (section 7.2). Writes keep a joined table joined and never leave a part
 * with no rows.
 */
export class Table {
  private readonly at: TableRunPart;

  constructor(
    /** The `w:tbl` element pair: any part of the table. */
    element: Element<wml.Tbl>,
    /** The content array holding the element. */
    container: Element[],
    /** The body the table is in (the part's), for addresses and paragraph ids. */
    readonly parentBody: Body,
  ) {
    this.at = { element, container };
  }

  /**
   * Each `w:tbl` of the table, in order, with the array holding it: one for a table on its own, several for touching
   * tables Word joins (CR-038 section 7.2). Read afresh from where the table stands.
   */
  get parts(): TableRunPart[] {
    return tableRunOf(this.at.element, this.at.container, defaultTableStyleIdOf(this.parentBody.package_));
  }

  /** The `w:tbl` element pair: the first part's. */
  get element(): Element<wml.Tbl> {
    return this.parts[0]!.element;
  }

  /** The content array holding the first part. */
  get container(): Element[] {
    return this.parts[0]!.container;
  }

  /** The table value (docx4j: the Tbl): the first part's. */
  get tbl(): wml.Tbl {
    return this.element.value;
  }

  get index(): number {
    const first = this.parts[0]!;
    return first.container.indexOf(first.element);
  }

  /** The rows a reader sees, every part's in order. Internal. */
  rowList(): Located<wml.Tr>[] {
    return this.parts.flatMap((part) => rowsOf(part.element.value, 'read'));
  }

  get rowCount(): number {
    return this.rowList().length;
  }

  get rows(): TableRow[] {
    return this.rowList().map((r) => new TableRow(r.element, r.container, this));
  }

  /**
   * The table's range (Office JS `Table.getRange`; CR-014 phase 1): 'Whole' from its first cell's start to its
   * last cell's end, its text the table's in `body.text`'s form, every row ended `\r\n` as Word 365 gives it
   * (check 52); 'Start' and 'End' collapsed at those two ends, and 'After' at the start of the paragraph after
   * the table.
   */
  getRange(location: 'Whole' | 'Start' | 'End' | 'After' = 'Whole'): Range {
    const paragraphs = this.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs));
    const first = paragraphs[0];
    if (!first) throw new Docx4JException('This table holds no paragraph');
    const last = paragraphs[paragraphs.length - 1]!;
    if (location === 'Start') return first.getRange('Start');
    if (location === 'End') return last.getRange('End');
    const whole = first.rangeTo(last, true, '\r\n');
    return location === 'After' ? whole.getRange('After') : whole;
  }

  /** The text of every cell, row by row (Office JS values). */
  get values(): string[][] {
    return this.rows.map((row) => row.values);
  }
  set values(values: string[][]) {
    this.assertWritable();
    const rows = this.rows;
    rows.slice(0, values.length).forEach((row, i) => row.assertValuesWritable(values[i]!.length));   // nothing written before a refusal
    values.forEach((row, i) => { if (i < rows.length) rows[i]!.values = row; });
  }

  /**
   * The table style id (w:tblStyle; docx4j's name for it); '' when none is set. Extension, as on Paragraph. Set on every
   * part: set on the first alone, R3 would split the rest off (CR-038 section 7.2).
   */
  get styleId(): string {
    return this.tbl.tblPr?.tblStyle?.val ?? '';
  }
  set styleId(id: string) {
    this.assertWritable();
    for (const part of this.parts) {
      const tbl = part.element.value;
      if (id === '') { if (tbl.tblPr) delete tbl.tblPr.tblStyle; continue; }
      (tbl.tblPr ??= {}).tblStyle = { val: id };
    }
  }

  /**
   * The style's display name ('Table Grid'), as Office JS: a table naming none reads the default table style's, 'Table
   * Normal' (CR-038 section 7.14). Setting accepts a name or an id, as Paragraph; '' removes the table's own.
   */
  get style(): string {
    // a table naming no style is in the default table style, and Office JS names it so (CR-038 section 7.14): 'Table
    // Normal', or the package's own default's name; Word's built-in where the package has none
    const pkg = this.parentBody.package_;
    const id = this.styleId || defaultTableStyleIdOf(pkg) || 'TableNormal';
    return styleNameOf(pkg, id);
  }
  set style(name: string) {
    this.styleId = name === '' ? '' : styleIdOf(this.parentBody.package_, name);
  }

  /** The `Word.Style` value ('TableGrid'), or 'Other', as Office JS. */
  get styleBuiltIn(): string {
    return builtInOf(this.styleId);
  }
  set styleBuiltIn(value: string) {
    this.styleId = idOfBuiltIn(value);
  }

  /**
   * The number of leading header rows, as Office JS: rows that `isHeader` reads so, the first row too where the look's
   * first row is on (CR-038 section 7.14, the round core-ts-header-rows). Across a joined table's parts, so a header row in
   * a later part counts only where every row before it is one (gold-w19b's header-b, phase 0b's tt-b04).
   */
  get headerRowCount(): number {
    const rows = this.rows;
    let n = 0;
    while (n < rows.length && rows[n]!.isHeader) n++;
    return n;
  }
  /**
   * As Office JS writes it (th12 to th14): `w:tblHeader` on the first `count` rows and off the rest, and the look's first
   * row turned on where `count` is more than 0 and off where it is 0, both forms of the first part's `w:tblLook` written.
   */
  set headerRowCount(count: number) {
    this.assertWritable();
    for (const row of this.rows) row.assertWritable();
    this.rows.forEach((row, i) => { row.isHeader = i < count; });
    setFirstRowLook(this.tbl, count > 0);
  }

  /**
   * The cell at a row and cell index; throws when there is none, as Office JS's getCell does. At the place of a vertical
   * merge's continuation it throws `ItemNotFound`, as Word 365 does (CR-002 section 67.3, ts07). Office JS doesn't count a
   * continuation among its row's cells at all, so its later cells' indexes are one less there; `cells`, `cellCount` and
   * the addresses here still count it, since an address names a `w:tc` (section 67.4).
   */
  getCell(rowIndex: number, cellIndex: number): TableCell {
    const row = this.rows[rowIndex];
    if (!row) throw new Docx4JException(`No row ${rowIndex} in this table (${this.rowCount} rows)`);
    const cell = row.cells[cellIndex];
    if (!cell) throw new Docx4JException(`No cell ${cellIndex} in row ${rowIndex} (${row.cellCount} cells)`);
    if (isContinuation(cell.tc)) throw new ItemNotFound(`Cell ${cellIndex} in row ${rowIndex} continues a vertical merge from the row above`);
    return cell;
  }

  /**
   * The context the table's cells are formatted in: over every part, the first part's style and band sizes, each row
   * under its own part's look (CR-038 D7). Internal, for the shading reads.
   */
  tableContext(resolver: PropertyResolver): TableContext {
    return resolver.tableContextOver(this.parts.map((part) => part.element.value));
  }

  /**
   * Office JS `Table.shadingColor` (CR-002 section 67): what Word reads for every cell, `#RRGGBB` where they agree, '' where
   * nothing shades them, null where they differ (typed as Office JS types it). A cell reads its own shading, else its
   * table style's; never the table's own `w:tblPr/w:shd`.
   */
  get shadingColor(): string {
    const resolver = this.parentBody.propertyResolver;
    const context = this.tableContext(resolver);
    return agreed(this.rowList().flatMap((row) => rowShadings(resolver, context, row.element.value))) as string;
  }
  /**
   * Writes Word's shading of the colour (`#RRGGBB`, six hex digits or a CSS name) on the table's own `w:tblPr` and on
   * every cell, as Word does, tracked where tracking is on; on every part of a joined table. `""` or `null`, which Word
   * fails on (WD-004), takes the table's and every cell's own shading away, so a table style's shows (section 67.3's E1).
   */
  set shadingColor(value: string) {
    this.assertWritable();
    const colour = shadingColorOf(value, 'Table.shadingColor');
    for (const part of this.parts) shadeTable(part.element.value, colour, this.changeTracker);
  }

  /**
   * Adds rows at the start or the end, with the column count and widths of this table: of its first part at the start and
   * of its last at the end, into that part (CR-038 section 7.2, tt-b17 and tt-b18).
   */
  addRows(location: 'Start' | 'End', rowCount: number, values?: string[][]): TableRow[] {
    this.assertWritable();
    const parts = this.parts;
    const tbl = (location === 'Start' ? parts[0]! : parts[parts.length - 1]!).element.value;
    const widths = columnWidthsOf(tbl);
    const added: Element<wml.Tr>[] = [];
    for (let i = 0; i < rowCount; i++) added.push(rowElement(widths, values?.[i]));
    // New rows go into the table's own content, not into a row-level content control.
    const container = (tbl.content ??= []) as Element[];
    const first = rowsOf(tbl, 'read')[0];
    const at = location === 'Start' && first && first.container === container ? container.indexOf(first.element) : location === 'Start' ? 0 : container.length;
    container.splice(at, 0, ...added);
    for (const row of added) linkParents(row, tbl);
    assignParaIds(tbl, added);
    markRowsInserted(this.changeTracker, added);
    return added.map((element) => new TableRow(element, container, this));
  }

  /**
   * Removes `rowCount` rows from `rowIndex` (one by default), as Office JS, across a joined table's parts. Untracked, a
   * part left with no rows goes, as Word drops an empty `w:tbl` (CR-098 §2.3; tt-b20). While the package tracks
   * changes the rows stay and take a `w:trPr/w:del` instead (CR-002 phase F).
   */
  deleteRows(rowIndex: number, rowCount = 1): void {
    this.assertWritable();
    // indices count the rows a reader sees; a row in a branch is not deleted from here (D4)
    const parts = this.parts;
    const rows = this.rows.slice(rowIndex, rowIndex + rowCount);
    for (const row of rows) row.assertWritable();
    const tracker = this.changeTracker;
    if (tracker) { markRowsDeleted(tracker, rows.map((row) => row.element), this.parentBody); return; }
    for (const row of rows.reverse()) {
      const i = row.container.indexOf(row.element);
      if (i >= 0) row.container.splice(i, 1);
    }
    dropEmptyParts(parts);
  }

  /**
   * Adds columns at the start or the end (Office JS `Table.addColumns`), the new cells taking the
   * properties and width of the column beside them - the one to the right of the boundary when
   * there is one, else the left - in the table's layout mode as Word 365 writes it (CR-002 section
   * 42, checks 39 and 40): fixed copies the width and grows the table past the margin, AutoFit to
   * window rescales the grid and writes the cells' percentages again, AutoFit to contents stays
   * automatic. `values` is by row, then by new column. Returns the new cells per row, an extension
   * (Office JS returns nothing); a row whose skipped columns grew instead has none. Tracked, the
   * table change is recorded as Office JS records one and the new cells' text is an insertion.
   *
   * On a joined table, written to every part where the parts share one grid, and refused with `GeneralException` where
   * they don't, nothing changed, as Word does (CR-038 D9, tt-b13 to tt-b16).
   */
  addColumns(location: 'Start' | 'End', columnCount: number, values?: string[][]): TableCell[][] {
    this.assertWritable();
    const at = location === 'Start' ? 0 : this.columnWidths().length;
    return this.insertColumnsAt(at, columnCount, values, 'Table.addColumns');
  }

  /** Inserts grid columns at a boundary in every part (D9). Internal: `addColumns` and `TableCell.insertColumns`. */
  insertColumnsAt(gridIndex: number, columnCount: number, values: string[][] | undefined, member: string): TableCell[][] {
    const parts = this.oneGrid(member);
    const cells: Element<wml.Tc>[][] = [];
    let row = 0;
    for (const part of parts) {
      const tbl = part.element.value;
      const read = rowsOf(tbl, 'read').length;
      const inserted = insertGridColumns(tbl, this.textWidth(), gridIndex, columnCount, values?.slice(row, row + read), this.changeTracker);
      assignParaIds(tbl, inserted.cells);
      cells.push(...inserted.cells.slice(0, read));
      row += read;
    }
    return this.cellViewsOf(cells);
  }

  /**
   * Removes `columnCount` grid columns from `columnIndex` (one by default; Office JS
   * `Table.deleteColumns`): a cell covering only those columns goes, one spanning further shrinks.
   * Tracked, the cells still go and the table change is recorded, as Office JS's deletion leaves
   * it (section 42.3; check 40c; Word's own is not tracked at all, known issues entry 2). On a joined table, from every
   * part where they share one grid, else refused with `GeneralException` (CR-038 D9).
   */
  deleteColumns(columnIndex: number, columnCount = 1): void {
    this.assertWritable();
    const parts = this.oneGrid('Table.deleteColumns');
    for (const part of parts) deleteGridColumns(part.element.value, this.textWidth(), columnIndex, columnCount, this.changeTracker);
    // a cell in any branch of a kept mc:AlternateContent keeps the table (CR-013 phase 2): counted outside
    // the branches alone, a table whose cells were all in one went with them
    const empty = (tbl: wml.Tbl): boolean => (tbl.tblGrid?.gridCol?.length ?? 0) === 0 || rowsOf(tbl, 'every').every((row) => cellsOf(row.element.value, 'every').length === 0);
    if (parts.every((part) => empty(part.element.value))) this.delete();
  }

  /**
   * The parts, where they share one grid, the same columns at the same widths (CR-038 D9: Word writes columns across
   * one grid, tt-b13 and tt-b14); else `GeneralException`, as Word fails `addColumns` and `deleteColumns` on
   * touching-tables-grid-shift's two grids (tt-b15, tt-b16).
   */
  private oneGrid(member: string): TableRunPart[] {
    const parts = this.parts;
    const textWidth = this.textWidth();
    const grids = parts.map((part) => gridWidthsOf(part.element.value, textWidth).join(','));
    if (grids.some((grid) => grid !== grids[0])) {
      throw new GeneralException(`${member}: the table's ${parts.length} parts don't share one grid, so Word refuses the column write (CR-038 D9)`);
    }
    return parts;
  }

  /** Which of Word's three layout modes the table is in: fixed, AutoFit to window, or AutoFit to contents (extension). */
  get layoutMode(): TableLayoutMode {
    return layoutModeOf(this.tbl);
  }

  /** The section's text width in twips, for the window mode and a percentage width. */
  textWidth(): number {
    return textWidthTwips(this.parentBody.container as { sectPr?: wml.SectPr });
  }

  /** Views of new cells, row by row. */
  cellViewsOf(cells: Element<wml.Tc>[][]): TableCell[][] {
    const rows = this.rows;
    return cells.map((rowCells, i) => {
      const row = rows[i];
      if (!row || rowCells.length === 0) return [];
      return row.cells.filter((cell) => rowCells.includes(cell.element));
    });
  }

  /**
   * Removes the table from its container, every part of it, the bookmarks between them staying where they are; tracked,
   * every row is marked deleted instead (CR-038 section 7.2, tt-b25).
   */
  delete(): void {
    this.assertWritable();
    const parts = this.parts;
    const tracker = this.changeTracker;
    // every branch's rows (CR-013 phase 3)
    if (tracker) {
      markRowsDeleted(tracker, parts.flatMap((part) => rowsOf(part.element.value, 'every').map((row) => row.element)), this.parentBody);
      return;
    }
    for (const part of parts.slice().reverse()) {
      const i = part.container.indexOf(part.element);
      if (i >= 0) part.container.splice(i, 1);
    }
  }

  /** The package's change tracker while `changeTrackingMode` is on (CR-002 phase F). */
  get changeTracker(): ChangeTracker | undefined {
    return this.parentBody.changeTracker;
  }

  /** The cell this table is nested in, if any (extension). */
  get parentTableCell(): TableCell | undefined {
    return cellOf(this.tbl, this.parentBody);
  }

  /** How many tables deep the table is: 1 for a table in a story, plus one for each cell it is in (Office JS `nestingLevel`, WordApi 1.3; CR-038 D10). */
  get nestingLevel(): number {
    let level = 1;
    for (let o = (this.tbl as { PARENT?: object }).PARENT; o; o = (o as { PARENT?: object }).PARENT) {
      if (typeNameOf(o) === 'org_docx4j_wml.Tc') level++;
    }
    return level;
  }

  /**
   * The paragraph after the table in its story, in document order (Office JS `Table.getParagraphAfter`, WordApi 1.3; CR-038
   * D10): the paragraph after the last part; `ItemNotFound` where there is none.
   */
  getParagraphAfter(): Paragraph {
    const last = this.lastParagraph();
    const paragraphs = this.parentBody.paragraphs;
    const i = last ? paragraphs.findIndex((p) => p.p === last.p) : -1;
    const after = i >= 0 ? paragraphs[i + 1] : undefined;
    if (!after) throw new ItemNotFound('There is no paragraph after this table');
    return after;
  }

  /** The paragraph before the table in its story, in document order (Office JS `Table.getParagraphBefore`; D10); `ItemNotFound` where there is none. */
  getParagraphBefore(): Paragraph {
    const first = this.rows[0]?.cells[0]?.paragraphs[0];
    const paragraphs = this.parentBody.paragraphs;
    const i = first ? paragraphs.findIndex((p) => p.p === first.p) : -1;
    const before = i > 0 ? paragraphs[i - 1] : undefined;
    if (!before) throw new ItemNotFound('There is no paragraph before this table');
    return before;
  }

  /** The table's last paragraph: its last row's last cell's last, nested tables' included. */
  private lastParagraph(): Paragraph | undefined {
    const paragraphs = this.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs));
    return paragraphs[paragraphs.length - 1];
  }

  /** The text of the table: a line per paragraph, each `Paragraph.text` (extension; CR-012 phase 4). */
  get text(): string {
    return this.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)).map((p) => p.text).join('\n');
  }

  /** The column widths in twips, from the grid or from the first row (extension): the first part's. */
  columnWidths(): number[] {
    return columnWidthsOf(this.tbl);
  }

  /** True for a table in the selected branch of a kept block-level `mc:AlternateContent` (CR-013 phase 2), any part of it: read-only (D4). */
  get inBranch(): boolean {
    return this.parts.some((part) => inBranch(part.element.value));
  }

  /** Refuses a write to a table in a branch (CR-013 D4), any part of it. Internal: the table's mutators call it first. */
  assertWritable(): void {
    for (const part of this.parts) assertOutsideBranch(part.element.value, 'Table');
  }
}

/** A `w:tbl`'s column widths in twips, from the grid or from the first row. */
function columnWidthsOf(tbl: wml.Tbl): number[] {
  const grid = tbl.tblGrid?.gridCol;
  if (grid && grid.length) return grid.map((c) => c.w ?? Math.floor(DEFAULT_WIDTH / grid.length));
  const first = rowsOf(tbl, 'read')[0];
  const cells = first ? cellsOf(first.element.value, 'read') : [];
  const n = Math.max(1, cells.length);
  const each = Math.floor(DEFAULT_WIDTH / n);
  return Array.from({ length: n }, (_, i) => cells[i]?.element.value.tcPr?.tcW?.w ?? each);
}

/** Removes a part left with no rows, as Word drops an empty `w:tbl` (CR-098 §2.3); not the last one standing. */
function dropEmptyParts(parts: readonly TableRunPart[]): void {
  const empty = parts.filter((part) => rowsOf(part.element.value, 'every').length === 0);
  if (empty.length === parts.length) empty.shift();   // a table of no rows is the caller's, as before
  for (const part of empty) {
    const i = part.container.indexOf(part.element);
    if (i >= 0) part.container.splice(i, 1);
  }
}

/** A subset of Office JS `Word.TableRow` over a `w:tr`. */
export class TableRow {
  constructor(
    readonly element: Element<wml.Tr>,
    /** The array holding the row: the table's content, or a row-level content control's. */
    readonly container: Element[],
    readonly parentTable: Table,
  ) {}

  get tr(): wml.Tr {
    return this.element.value;
  }

  /** The row's index among the table's rows, counted across a joined table's parts (CR-038 section 7.2). */
  get rowIndex(): number {
    return this.parentTable.rowList().findIndex((r) => r.element === this.element);
  }

  /** The `w:tbl` the row is in: its own part of a joined table. */
  get partTbl(): wml.Tbl {
    return (ancestorTable(this.tr) ?? this.parentTable.tbl) as wml.Tbl;
  }

  get cellCount(): number {
    return cellsOf(this.tr, 'read').length;
  }

  get cells(): TableCell[] {
    return cellsOf(this.tr, 'read').map((c) => new TableCell(c.element, c.container, this));
  }

  /** The text of the row's cells. */
  get values(): string[] {
    return this.cells.map((c) => c.text);
  }
  set values(values: string[]) {
    this.assertValuesWritable(values.length);
    const cells = this.cells;
    values.forEach((v, i) => { if (i < cells.length) cells[i]!.value = v; });
  }

  /**
   * A header row, as Office JS reads it (CR-038 section 7.14, the round core-ts-header-rows): the row carries
   * `w:tblHeader` (it repeats at the top of every page), or it is the table's first row and the first part's `w:tblLook`
   * has its first row on, `04A0` where the table states none (th01 to th10). Setting it (an extension; Office JS's is
   * read-only) writes `w:tblHeader` alone, so a first row the look makes a header reads one still.
   */
  get isHeader(): boolean {
    const item = this.trPrItem('tblHeader');
    if (item !== undefined && (item.value as wml.BooleanDefaultTrue).val !== false) return true;
    return firstRowLookOn(this.parentTable.tbl) && this.parentTable.rowList()[0]?.element === this.element;
  }
  set isHeader(header: boolean) {
    this.assertWritable();
    const items = this.tr.trPr?.cnfStyleOrDivIdOrGridBefore;
    const at = items?.findIndex((i) => i.name.localPart === 'tblHeader') ?? -1;
    if (!header) { if (items && at >= 0) items.splice(at, 1); return; }
    if (at >= 0) return;
    const trPr = (this.tr.trPr ??= {});
    (trPr.cnfStyleOrDivIdOrGridBefore ??= []).push(el.tblHeader({}) as never);
  }

  /**
   * Office JS `TableRow.shadingColor` (CR-002 section 67): what Word reads for the row's cells, `#RRGGBB` where they agree,
   * '' where nothing shades them, null where they differ; a vertical merge's continuation isn't among them, as Office JS
   * counts a row's cells.
   */
  get shadingColor(): string {
    const resolver = this.parentTable.parentBody.propertyResolver;
    return agreed(rowShadings(resolver, this.parentTable.tableContext(resolver), this.tr)) as string;
  }
  /**
   * Writes Word's shading of the colour on each `w:tc` of the row, a merge's continuation among them and never a restart
   * in another row, as Word does; so on a row a merge reaches from above, the merged cell keeps the colour of its first
   * row, which is the one Word draws. `""` or `null` takes the cells' own shading away (section 67.3's E1).
   */
  set shadingColor(value: string) {
    this.assertWritable();
    shadeRow(this.tr, shadingColorOf(value, 'TableRow.shadingColor'), this.parentTable.changeTracker);
  }

  /** New rows before or after this one, with its table's columns: in a joined table, in the row's own part, on its columns (CR-038 section 7.2). */
  insertRows(location: 'Before' | 'After', rowCount: number, values?: string[][]): TableRow[] {
    this.assertWritable();
    const tbl = this.partTbl;
    const widths = columnWidthsOf(tbl);
    const added: Element<wml.Tr>[] = [];
    for (let i = 0; i < rowCount; i++) added.push(rowElement(widths, values?.[i]));
    const at = this.container.indexOf(this.element) + (location === 'After' ? 1 : 0);
    this.container.splice(at, 0, ...added);
    const owner = ownerOfArray(this.container, tbl) ?? tbl;
    for (const row of added) linkParents(row, owner);
    assignParaIds(tbl, added);
    markRowsInserted(this.parentTable.changeTracker, added);
    return added.map((element) => new TableRow(element, this.container, this.parentTable));
  }

  /**
   * Removes the row; tracked, it stays and takes a `w:trPr/w:del` (CR-002 phase F). Untracked, a part of a joined table it
   * leaves with no rows goes (CR-038 section 7.2).
   */
  delete(): void {
    this.assertWritable();
    const tracker = this.parentTable.changeTracker;
    if (tracker) { markRowsDeleted(tracker, [this.element], this.parentTable.parentBody); return; }
    const parts = this.parentTable.parts;
    const i = this.container.indexOf(this.element);
    if (i >= 0) this.container.splice(i, 1);
    dropEmptyParts(parts);
  }

  /** True for a row in a branch of a kept `mc:AlternateContent`, or in a table in one (CR-013 phase 2): read-only (D4). */
  get inBranch(): boolean {
    return inBranch(this.tr);
  }

  /** Refuses a write to a row in a branch (CR-013 D4). Internal. */
  assertWritable(): void {
    assertOutsideBranch(this.tr, 'TableRow');
  }

  /** Refuses `values` of `count` cells where the row, or one of those cells, is in a branch. Internal. */
  assertValuesWritable(count: number): void {
    this.assertWritable();
    for (const cell of this.cells.slice(0, count)) cell.assertWritable();
  }

  private trPrItem(localPart: string): Element | undefined {
    return this.tr.trPr?.cnfStyleOrDivIdOrGridBefore?.find((i) => i.name.localPart === localPart);
  }
}

/** A subset of Office JS `Word.TableCell` over a `w:tc`: a body of its own, plus its position. */
export class TableCell {
  constructor(
    readonly element: Element<wml.Tc>,
    /** The array holding the cell: the row's content, or a cell-level content control's. */
    readonly container: Element[],
    readonly parentRow: TableRow,
  ) {}

  get tc(): wml.Tc {
    return this.element.value;
  }

  get parentTable(): Table {
    return this.parentRow.parentTable;
  }

  get rowIndex(): number {
    return this.parentRow.rowIndex;
  }

  get cellIndex(): number {
    return cellsOf(this.parentRow.tr, 'read').findIndex((c) => c.element === this.element);
  }

  /**
   * The cell's content as a `Body` (Office JS TableCell.body): the same part and package as the
   * table's body, addressed from the cell (`body/4/0/1`).
   */
  get body(): Body {
    const parent = this.parentTable.parentBody;
    return parent.sub(this.tc as { content?: Element[] }, parent.addressOf(this) ?? parent.prefix);
  }

  get paragraphs(): Paragraph[] {
    return this.body.paragraphs;
  }

  get tables(): Table[] {
    return this.body.tables;
  }

  /**
   * The cell's text as Office JS's `tableCell.value` gives it: its body's text (`Body.text`), its paragraphs'
   * `Paragraph.text` a mark `\r` apart (check 51: `value`, `values` and `body.text` alike).
   */
  get text(): string {
    return this.body.text;
  }

  /** Office JS TableCell.value: the text, replaced as one paragraph when set. */
  get value(): string {
    return this.text;
  }
  set value(text: string) {
    const body = this.body;
    // in a cell a bound control is round, the text goes in place of its paragraph's and into the data, which Word shows (CR-002 section 73)
    if (body.paragraphs.length > 0 && replacedInPlace(this.tc, body)) { body.insertText(text, 'Replace'); return; }
    body.clearContent(false);   // its own paragraph ends the cell (CR-002 section 55)
    body.insertParagraph(text, 'End').syncBoundNodes();   // a control round the cell, the row or the table
  }

  insertParagraph(text: string, location: 'Start' | 'End'): Paragraph {
    return this.body.insertParagraph(text, location);
  }

  insertText(text: string, location: 'Start' | 'End' | 'Replace'): Range {
    return this.body.insertText(text, location);
  }

  /** The cell width in points (w:tcW in twips), as Office JS reports it; 0 when it is not a fixed width. */
  get width(): number {
    const w = this.tc.tcPr?.tcW;
    return w?.type === 'dxa' ? (w.w ?? 0) / TWIPS_PER_POINT : 0;
  }
  /**
   * Written in the form the cell states, else its table, else twips (CR-002 section 42.2 item 4): a
   * cell in percent takes the points as a share of the section's text width; `auto` becomes twips,
   * a stated width being what was asked for.
   */
  set width(points: number) {
    this.assertWritable();
    // within the range Word 365 stores w:tcW/@w:w in, a percentage's fiftieths too (CR-002 section 65), before anything changes
    const pct = widthTypeOf(this.tc, this.parentRow.partTbl) === 'pct';
    const w = pct
      ? withinWord('TableCell.width', points, WORD_STORAGE.tcWPct, Math.round((Math.round(points * TWIPS_PER_POINT) * 5000) / this.parentTable.textWidth()))
      : withinWord('TableCell.width', points, WORD_STORAGE.tcWDxa);
    const tcW = ((this.tc.tcPr ??= {}).tcW ??= {});
    tcW.w = w;
    tcW.type = pct ? 'pct' : 'dxa';
  }

  /**
   * New columns before or after this cell (Office JS `TableCell.insertColumns`), the new cells
   * taking this cell's properties and width, as `Table.addColumns` does. Returns the new cells per
   * row (extension).
   */
  insertColumns(location: 'Before' | 'After', columnCount: number, values?: string[][]): TableCell[][] {
    this.assertWritable();
    const range = gridRangeOf(this.parentRow.tr, this.tc);
    if (!range) throw new Docx4JException('This cell is not in its row');
    return this.parentTable.insertColumnsAt(location === 'Before' ? range.start : range.end, columnCount, values, 'TableCell.insertColumns');
  }

  /** Removes the grid columns this cell covers (Office JS `TableCell.deleteColumn`); tracked as `Table.deleteColumns` is. */
  deleteColumn(): void {
    this.assertWritable();
    const range = gridRangeOf(this.parentRow.tr, this.tc);
    if (!range) throw new Docx4JException('This cell is not in its row');
    this.parentTable.deleteColumns(range.start, range.end - range.start);
  }

  /** True for a cell in a branch of a kept `mc:AlternateContent`, or in a row or table in one (CR-013 phase 2): read-only (D4). */
  get inBranch(): boolean {
    return inBranch(this.tc);
  }

  /** Refuses a write to a cell in a branch (CR-013 D4); its body's writes refuse too. Internal. */
  assertWritable(): void {
    assertOutsideBranch(this.tc, 'TableCell');
  }

  /**
   * Office JS `TableCell.shadingColor` (CR-002 section 67): the colour Word draws the cell in, `#RRGGBB`, or '' for none:
   * its own shading, else its table style's through the conditions it is under, a theme colour as drawn.
   */
  get shadingColor(): string {
    const resolver = this.parentTable.parentBody.propertyResolver;
    return cellShadingOf(resolver, this.parentTable.tableContext(resolver), this.parentRow.tr, this.tc);
  }
  /** Writes Word's shading of the colour on the cell; `""` or `null` takes its own away (section 67.3's E1). */
  set shadingColor(value: string) {
    this.assertWritable();
    shadeCell(this.tc, shadingColorOf(value, 'TableCell.shadingColor'), this.parentTable.changeTracker);
  }

  /** Office JS TableCell.columnWidth, the same value. */
  get columnWidth(): number {
    return this.width;
  }
  set columnWidth(points: number) {
    this.width = points;
  }
}

/** A `w:tr` of cells of the given widths (twips), one paragraph per cell (the builders' `tr`/`tc`). */
function rowElement(widths: number[], values?: string[]): Element<wml.Tr> {
  return rowOf(widths.map((_, i) => values?.[i] ?? ''), { widths }) as Element<wml.Tr>;
}

/** The typed object whose content array this is, for PARENT links (the table, or a row-level control's content). */
function ownerOfArray(container: Element[], tbl: wml.Tbl): object | undefined {
  if (tbl.content === (container as never)) return tbl;
  for (const item of (tbl.content ?? []) as Element[]) {
    const v = item.value;
    if (typeof v !== 'object' || v === null) continue;
    const sdtContent = (v as { sdtContent?: { content?: Element[] } }).sdtContent;
    if (sdtContent && sdtContent.content === container) return sdtContent;
  }
  return undefined;
}

/**
 * The cell a value is in, from its PARENT links; undefined when it is not in a table. Shared by
 * `Paragraph.parentTableCell` and `Table.parentTableCell`.
 */
export function cellOf(value: object, parentBody: Body): TableCell | undefined {
  let tc: wml.Tc | undefined;
  let current: object | undefined = value;
  for (let guard = 0; current && guard < 64; guard++) {
    if (typeNameOf(current) === 'org_docx4j_wml.Tc') { tc = current as wml.Tc; break; }
    current = (current as { PARENT?: object }).PARENT;
  }
  if (!tc) return undefined;
  // cell-level content controls sit between the cell and the row, nested to any depth
  const tr = ancestorOf(tc, 'org_docx4j_wml.Tr');
  if (!tr) return undefined;
  const tbl = ancestorTable(tr);
  if (!tbl) return undefined;
  const tblContainer = childrenOf(((tbl as { PARENT?: object }).PARENT ?? {}) as object);
  const tblElement = tblContainer?.find((e) => e.value === tbl) as Element<wml.Tbl> | undefined;
  if (!tblElement || !tblContainer) return undefined;
  const table = new Table(tblElement, tblContainer, parentBody);
  const row = rowsOf(tbl, 'read').find((r) => r.element.value === tr);
  if (!row) return undefined;
  const rowView = new TableRow(row.element, row.container, table);
  const cell = cellsOf(tr, 'read').find((c) => c.element.value === tc);
  return cell ? new TableCell(cell.element, cell.container, rowView) : undefined;
}

/**
 * The w:tbl a row is in, through the row-level content controls around it, nested to any depth: a repeating section's
 * item inside the section puts four holders between the row and its table (the editor's finding on `invoice2013.docx`, 2026-10-26; CR-002 section 64).
 */
function ancestorTable(tr: object): wml.Tbl | undefined {
  return ancestorOf(tr, 'org_docx4j_wml.Tbl') as wml.Tbl | undefined;
}

/**
 * The nearest ancestor of a type. Only holders stand between a cell and its row, or a row and its table (content
 * controls, custom XML, a kept `mc:AlternateContent`'s branch), so the nearest is the one; the guard only stops a cycle.
 */
function ancestorOf(value: object, typeName: string): object | undefined {
  let current: object | undefined = (value as { PARENT?: object }).PARENT;
  for (let guard = 0; current && guard < 256; guard++) {
    if (typeNameOf(current) === typeName) return current;
    current = (current as { PARENT?: object }).PARENT;
  }
  return undefined;
}

/**
 * A deleted row is `w:trPr/w:del` on it **and** its whole content marked deleted, which is what
 * Word writes and what it needs to show the row struck out: every run of every cell in a `w:del`
 * with `w:delText` for its text, and every paragraph mark `w:pPr/w:rPr/w:del` (CR-002 section 13).
 * The mirror of `markRowsInserted`. Rows of a nested table go the same way.
 */
function markRowsDeleted(tracker: ChangeTracker, rows: Element<wml.Tr>[], parentBody: Body): void {
  // every branch of a kept mc:AlternateContent among the cells and in them (CR-013 phase 3)
  for (const row of rows.slice().reverse()) {
    tracker.markRowDeleted(row.value);
    for (const cell of cellsOf(row.value, 'every')) parentBody.sub(cell.element.value as { content?: Element[] }).markContentDeleted(tracker);
  }
}

/** Whether a table's own `w:tblLook` has its first row on, as Word reads it: `04A0`, on, where it states none (th07). */
function firstRowLookOn(tbl: wml.Tbl): boolean {
  return lookOf(tbl.tblPr?.tblLook).firstRow;
}

/**
 * Turns a table's look's first row on or off as Office JS's `headerRowCount` does (th12, th13), writing the `w:tblLook`
 * in both forms, the `w:val` bitmask and the six attributes, as Word writes it; nothing where it already reads so.
 */
function setFirstRowLook(tbl: wml.Tbl, on: boolean): void {
  if (firstRowLookOn(tbl) === on) return;
  const look = { ...lookOf(tbl.tblPr?.tblLook), firstRow: on };
  const bits = (look.firstRow ? 0x20 : 0) | (look.lastRow ? 0x40 : 0) | (look.firstColumn ? 0x80 : 0) | (look.lastColumn ? 0x100 : 0)
    | (look.hBand ? 0 : 0x200) | (look.vBand ? 0 : 0x400);
  const flag = (b: boolean): '1' | '0' => (b ? '1' : '0');
  (tbl.tblPr ??= {}).tblLook = {
    val: bits.toString(16).toUpperCase().padStart(4, '0'),
    firstRow: flag(look.firstRow), lastRow: flag(look.lastRow), firstColumn: flag(look.firstColumn), lastColumn: flag(look.lastColumn),
    noHBand: flag(!look.hBand), noVBand: flag(!look.vBand),
  };
}

/** A new row is an insertion: `w:trPr/w:ins` on it and a `w:ins` around every run it holds. */
function markRowsInserted(tracker: ChangeTracker | undefined, rows: Element<wml.Tr>[]): void {
  if (!tracker) return;
  for (const row of rows) {
    if (!row.value.trPr?.ins) tracker.markRowInserted(row.value);
    // nested tables and block controls in a new row's cells too (CR-002 section 37), in every branch
    for (const cell of cellsOf(row.value, 'every')) trackInsertedBlocks(tracker, childrenOf(cell.element.value));
  }
}
