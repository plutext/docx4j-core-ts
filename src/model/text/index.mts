// The text model (CR-012): docx4j's org.docx4j.model.text, held to the text extraction specification.
export { Texts } from './Texts.mjs';
export { TextContext, PackageTrees, type TextPackage } from './TextContext.mjs';
export {
  TextOptions, TextOptionError, TEXT_OPTION_NAMES,
  type TextOptionsInit, type TextModelView, type TextInclude, type TextFields, type TextBindings, type TextSymbols,
  type TextMath, type TextTables, type TextMarkupDetail, type TextLayout, type TextDropCaps, type TextSmallCaps, type TextStruck, type TextRepair, type TextProfile,
} from './TextOptions.mjs';
export {
  TextResult, TextBlock, TextRun, TextRow, TextCell, TextField, TextNumbering, TextRevision, TextWarning, TextComment,
  TextImage, ImageDescription, AltTextDescriber,
  type ImageDescriber, type TextBlockKind, type TextStory, type TextRunKind, type NoteType, type TextRunSource,
  type TextVerticalAlignment,
} from './TextResult.mjs';
export { PlainText, INDENT_SPACES, LISTED_FORMAT_NOTE } from './PlainText.mjs';
export { CaseMapping } from './CaseMapping.mjs';
export { LinkTargets } from './LinkTargets.mjs';
// the inspector (CR-036, WD section 9; docx4j CR-050)
export { Inspect, type InspectPackage } from './Inspect.mjs';
export { Inspection, INSPECT_LIMITATIONS, type InspectStatus, type InspectCounts } from './Inspection.mjs';
export {
  InspectFinding, InspectLocation, InspectReveal,
  type InspectVisible, type InspectGroup, type InspectFormat, type InspectCapability,
} from './InspectFinding.mjs';
export { InspectEntry, InspectReason } from './InspectRun.mjs';
export {
  MarkdownExporter, MarkdownExportOptions,
  type MarkdownExportOptionsInit, type MarkdownImage, type MarkdownImageDestination, type MarkdownBlock, type MarkdownBlocks,
} from './MarkdownExporter.mjs';
