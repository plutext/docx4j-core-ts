// A table's or a cell's left and right margins as Word 365 reads them (docx4j's `org.docx4j.model.table.CellMargins`; CR-035 D3):
// `w:start` where it has a value, whatever the order, else `w:left`; `w:end`, else `w:right`. In a right-to-left table `w:start`
// is still the left on the page (round cr089-w2).
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';

type Margins = wml.CTTblCellMar | wml.TcMar;

const either = (logical: wml.TblWidth | undefined, side: wml.TblWidth | undefined): wml.TblWidth | undefined => (
  logical?.w !== undefined ? logical : side
);

/** The left margin; undefined where none is stated. */
export const cellMarginLeft = (m: Margins | undefined): wml.TblWidth | undefined => either(m?.start, m?.left);
/** The right margin; undefined where none is stated. */
export const cellMarginRight = (m: Margins | undefined): wml.TblWidth | undefined => either(m?.end, m?.right);
