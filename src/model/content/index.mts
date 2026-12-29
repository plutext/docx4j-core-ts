// The content API (CR-002 phases B, C, D, F and G): Office JS shapes over the docx4j tree.
export { Body, type Address, type BlockElement, type Outline, type OutlineParagraph, type OutlineTable } from './Body.mjs';
export { Paragraph, type Alignment } from './Paragraph.mjs';
export { Range } from './Range.mjs';
export { BUILT_IN_STYLES, builtInOf, idOfBuiltIn, displayNameOf, styleNameOf, styleIdOf, type BuiltInStyle } from './styles.mjs';
export { Comment, addCommentEntry } from './Comment.mjs';
// lists (CR-002 phase H)
export {
  List, ListItem, ListItemNotFoundError, NumberingFacade, listsOf, listLabelsOf, numberingEmulatorOf, levelOf,
  type ListLevelType, type ListNumbering, type ListBullet, type StartListOptions, type ListLabel, type ChosenListIds,
} from './List.mjs';
export { type Author, type CommentContent, type CommentOptions, type CommentEntry, type CommentParts, type CommentPartsAccess, type CommentsExtensible, type CommentMarker, COMMENT_TEXT_STYLE, COMMENT_REFERENCE_STYLE, markersOf, markersOfParagraph, commentIdsOf } from './comments.mjs';
export { Font, type UnderlineType, type RPrHolder, type FontTracking } from './Font.mjs';
export { Table, TableRow, TableCell, cellOf, type TableRunPart } from './Table.mjs';
// tables that touch, as Word reads them: docx4j CR-098's rule R3 (CR-038 section 7.1, D12), and the editor's helpers (section 7.11)
export {
  apartBecause, tableRunsOf, tableRunOf, keptTablePropertiesChange, layoutOf, isBookmark, readerBlocks, defaultTableStyleIdOf, defaultTableStyleIn,
  tablePartsOf, joinedTableContextOf, cellContextIn, type TablesApart,
} from './touchingTables.mjs';
export {
  joinTables, splitTable, splitTableAt, deleteParagraphBetweenTables,
  type TableJoinOptions, type TableSplit, type ParagraphMarkTracker, type BetweenTablesOptions, type BetweenTablesDeletion,
} from './tableJoin.mjs';
// Word's rule for what a cell holds (CR-002 section 55; docx4j's TableRules)
export { endsWithParagraph, endWithParagraph } from './tableRules.mjs';
export { layoutModeOf, textWidthTwips, gridWidthsOf, widthTypeOf, insertGridColumns, deleteGridColumns, gridRangeOf, type TableLayoutMode, type ColumnInsertion } from './tableColumns.mjs';
export { InlinePicture, imageInfoOf, naturalSizeEmu, addImage, addImagePart, writableWidthEmu, type ImageFormat, type ImageInfo, type InlinePictureOptions, type NewPicture, type NewImagePart } from './InlinePicture.mjs';
export { ContentControl, collectControls, collectRunControls, W14_NS, W15_NS, type ContentControlType, type ContentControlForm, type ContentControlAppearance } from './ContentControl.mjs';
export { contentOf, isFlatOpc, rewriteRelationshipIds, type OoxmlOptions } from './ooxml.mjs';
export { importFlatOpc, type FragmentTarget, type FragmentOptions, type ImportedFragment, type FragmentCreated } from './fragments.mjs';
export {
  DEFAULT_ENTRIES, DEFAULT_PLACEHOLDER_ENTRY, DEFAULT_PLACEHOLDER_TEXT, defaultEntryFor, placeholderEntryOf, namePlaceholderEntry, type DefaultEntry,
} from './placeholders.mjs';
export {
  type SearchOptions, searchPattern, findAll, matchesOf, expandReplacement, officeMatches, type OfficeMatch, type SearchSegment,
  wildcardMatchesAcross, paragraphMarkPieces, type MarkedSegments, type MarkedMatch,
} from './search.mjs';
// the writers' rule for Office JS's characters, for a caller's own text (CR-002 section 60.9; the editor's UPSTREAM-25)
export { dropExcluded, officeItems } from './officeText.mjs';
export { segmentsOf, runsOf, runItemsOf, selectedBranchOf, isAlternateContent, childrenOf, rowsOf, cellsOf, BLOCK_LEVEL_TYPES, SDT_TYPES, runOf, paragraphOf, textOfView, revisionKindOf, officeItemText, emojiBranchOf, SYMEX_OFFICE_TEXT, hiddenRunsOf, type TextSegment, type Located, type TextView, type TextViewOptions, type SegmentOptions, type HiddenRuns, type AlternateLocation, type RevisionKind, type RevisionHolder } from './tree.mjs';
export { mathTextOf, mathLetter } from './mathText.mjs';
export { textBoxesOf, type AnchoredBox } from './textBoxes.mjs';
// change tracking (CR-002 phase F)
export { ResolvedView } from './ResolvedView.mjs';
export { TrackedChange, trackedChangesOfParagraph, trackedChangesOfRow, joinWithNext, type TrackedChangeType, type TrackedChangeKind, type TrackedChangeTarget, type NoteRemovals } from './TrackedChange.mjs';
export type { TrackedChangeFilter, TrackedChangeSelection } from './trackedChangeFilter.mjs';
export {
  ChangeTracker, trackerOf, calendarOf, dateOf, wordCalendarOf, revisionDateOf, copyRPr, markDeleted, markInserted, highestAnnotationId, MARKUP_TYPES,
  toDeletedText, toRestoredText, restoreRPr, restorePPr,
  trackInsertedParagraph, trackInsertedTable, trackInsertedBlocks, wrapNewRuns, wrapInsertedRuns, paraRPrOf, rowPrOf, pruneParagraphProperties,
  type ChangeTrackingMode, type TrackingHost, type TrackingScope, type TrackedPart,
} from './tracking.mjs';
// The objects package's builders, re-exported so that one import serves the content API and the tree it works on.
export { wml, wmlOne, p, r, t, br, tab, tbl, tr, tc, sdt, sdtPr, nextSdtId, sdtProperty, sdtKindOf, inlinePicture, rPrToElements, rPrFromElements, textOf, walk, walkAll, find, linkParents, applyRunOptions, readRunOptions, UNDERLINE_TO_WML, isElement, typeNameOf, W_NS, type Element, type Wrapper, type WmlOptions, type Raw, type Interpolated, type RunOptions, type RunFormatting, type ParagraphOptions, type TableOptions, type CellOptions, type SdtKind, type SdtForm, type SdtOptions } from '@docx4j/generated-objects-ts/builders/wml';
export { StylesFacade, type StylePackageLike, type EnsureStylesOptions } from './stylesFacade.mjs';
export { Section, SectionBody, PageSetup, type SectionHost, type HeaderFooterType } from './Section.mjs';
export { bindSnapshot, boundsOf, pathOf, type Bound, type BoundSnapshot } from './binder.mjs';
