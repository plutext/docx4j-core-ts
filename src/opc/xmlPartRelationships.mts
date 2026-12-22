/**
 * The relationship types whose target is an XML part (CR-037 section 4.1.1, D10 (c); WD 0.109's REQ-209 draft, the
 * portfolio's, 15 December 2026): ECMA-376 5th edition Part 1's, the text of ISO 29500-1, in their transitional form
 * (§11.3 WordprocessingML, §12.3 SpreadsheetML, §13.3 PresentationML, §14.2 DrawingML, §15.2 shared), and the two
 * ISO 29500-2 types Part 1 takes its parts from (§15.2.8, §15.2.12.1).
 *
 * A part a relationship names and the container lacks is XML where its relationship's type is here, and binary otherwise:
 * the type alone decides, as Word decides (check 84, CR-037 section 3.4), whatever content type or name the part has. So
 * `aFChunk`, `control`, `customProperty`, `oleObject` and `package`, whose parts ISO lets hold any content type, are
 * binary, and so are the image, audio, video, font, printer settings, thumbnail and `vmlDrawing` types, Word's
 * `recipientData` and `mailMergeRecipientData`, and any vendor's extension type (`commentsExtended`, `people`, ...).
 * A Strict package's types aren't listed, since this package doesn't read Strict.
 */
const OFFICE_DOCUMENT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

const OFFICE_DOCUMENT_XML = [
  // §11.3, WordprocessingML
  'comments', 'endnotes', 'fontTable', 'footer', 'footnotes', 'glossaryDocument', 'header', 'numbering', 'officeDocument',
  'settings', 'styles', 'webSettings',
  // §12.3, SpreadsheetML (comments, officeDocument and styles as above)
  'calcChain', 'chartsheet', 'connections', 'dialogsheet', 'drawing', 'externalLink', 'pivotCacheDefinition',
  'pivotCacheRecords', 'pivotTable', 'queryTable', 'revisionHeaders', 'revisionLog', 'sharedStrings', 'sheetMetadata',
  'table', 'tableSingleCells', 'usernames', 'volatileDependencies', 'worksheet', 'xmlMaps',
  // §13.3, PresentationML
  'commentAuthors', 'handoutMaster', 'notesMaster', 'notesSlide', 'presProps', 'slide', 'slideLayout', 'slideMaster',
  'slideUpdateInfo', 'tags', 'viewProps',
  // §14.2, DrawingML
  'chart', 'chartUserShapes', 'diagramColors', 'diagramData', 'diagramLayout', 'diagramQuickStyle', 'tableStyles', 'theme',
  'themeOverride',
  // §15.2, shared: custom XML data storage (bibliography, additional characteristics and content parts too), its properties,
  // the custom and extended properties
  'customXml', 'customXmlProps', 'custom-properties', 'extended-properties',
];

/** CR-037 section 4.1.1's list: a missing part is XML where its relationship's type is one of these. */
export const XML_PART_RELATIONSHIP_TYPES: ReadonlySet<string> = new Set([
  ...OFFICE_DOCUMENT_XML.map((t) => OFFICE_DOCUMENT + t),
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature',
]);

/** Whether a part of this relationship type is XML when the container lacks it (CR-037 D10 (c)): by the type alone. */
export function isXmlPartRelationship(type: string): boolean {
  return XML_PART_RELATIONSHIP_TYPES.has(type);
}
