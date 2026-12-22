// The Open Packaging layer: names, content types, containers, load and save.
export { PartName, CONTENT_TYPES_NAME } from './PartName.mjs';
export { ContentTypes, IMAGE_CONTENT_TYPES_BY_EXTENSION, isXmlContentType, isStoredUncompressed } from './ContentTypes.mjs';
export { ContentTypeManager, CONTENT_TYPES_NS } from './ContentTypeManager.mjs';
export { type PartStore, type PartSink, type PutOptions, MemoryPartStore, MemoryPartSink } from './PartStore.mjs';
export { ZipPartStore, ZipPartSink } from './ZipPartStore.mjs';
export { FlatOpcPartStore, FlatOpcPartSink, type FlatOpcSinkOptions, PKG_NS } from './FlatOpcPartStore.mjs';
export { loadPackage, type LoadOptions, type RepairMode, REPAIR_MODES } from './Load.mjs';
export { savePackage, type ValueNormalised, type SaveReport } from './Save.mjs';
export { mceKeep, mcePreprocess, createMcePreprocessor, resolveAlternateContent, preprocessAlternateContent, MCE_NS, KEPT_HOSTS, type McePreprocessOptions, type McBranchesDifferWarning, type McNothingSelectedWarning, type McUndeclaredPrefixWarning, type ValueKeptWarning, type ValueOutOfRangeWarning, type MisplacedContentWarning, type PartWarning, type MceResult } from './mce/preprocessor.mjs';
export { repairBreaksOutsideRuns, type BrOutsideRunWarning } from './repair/breaks.mjs';
export { resolveRunPropertiesAlternateContent } from './mce/runProperties.mjs';
export { symExCharacter, symExText, isSymEx, W16SE_NS } from './mce/symEx.mjs';
export { readMainPartRoot, type UnexpectedRootWarning } from './repair/mainRoot.mjs';
export type { ContentSkippedWarning } from './skipped.mjs';
export { UNDERSTOOD_NAMESPACES, TRAVERSAL_NAMESPACES } from './mce/understood.mjs';
export { XML_PART_RELATIONSHIP_TYPES, isXmlPartRelationship } from './xmlPartRelationships.mjs';
export { Docx4JException, InvalidFormatException, PartUnrecognisedException, PartUnmarshalException, MisplacedContentException, SaveLossException, type ContentLoss, DuplicateEntryException, type DuplicateEntryWarning, MultipleMainPartsException, type MultipleMainPartsWarning, RelationshipsNamespaceException, type RelationshipsNamespaceWarning, type RelationshipsNotReadWarning, DoctypeException, type DoctypeWarning, ExternalMainPartException, type ExternalMainPartWarning, PartContentMissingException, type MissingPartWarning, CyclicStylesException, PropertyResolverNotCreatedException } from './exceptions.mjs';
export { parseXml, serializeXml, serializeXmlPart, createDocument, encodeText, decodeXmlText, stripXmlDeclaration, base64Encode, base64Decode, childElements, XML_DECLARATION } from '../xml/dom.mjs';
// CR-033: a DOCTYPE read here, never by the platform's parser
export { readDoctype, hasDoctype, applyAttributeDefaults, DOCTYPE_LIMITS, type DoctypeSummary, type DoctypeReading, type DoctypeHolds, type AttributeDefault } from '../xml/doctype.mjs';
