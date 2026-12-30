// A section's side margins as Word 365 reads them (CR-035 D4).
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';

/** A margin `w:pgMar` doesn't state, or all of them where there is no `w:pgMar`: an inch (docx4j `PageDimensions.ABSENT_MARGIN_TWIPS`; round cr089-p5). */
export const ABSENT_PAGE_MARGIN_TWIPS = 1440;

/** The left and right page margins together, in twips. */
export function sideMarginsTwips(sectPr: wml.SectPr | undefined): number {
  return (sectPr?.pgMar?.left ?? ABSENT_PAGE_MARGIN_TWIPS) + (sectPr?.pgMar?.right ?? ABSENT_PAGE_MARGIN_TWIPS);
}
