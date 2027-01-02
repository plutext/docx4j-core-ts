# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

`@docx4j/core-ts`: the TypeScript counterpart of docx4j's `docx4j-core` module. It provides the Open
Packaging layer (packages, parts, relationships, content types; zip and flat OPC containers), the
typed parts (MainDocumentPart, StyleDefinitionsPart, ...) and the resolution utilities
(PropertyResolver, list numbering `Emulator`, font selection) over `@docx4j/generated-objects-ts`,
the generated Office Open XML object model (the counterpart of `docx4j-generated-objects`), and
the `@docx4j/jsonix` runtime. Design and scope live in `docs/change-requests/`; CR-001 is the
engine and is the spec for everything below.

**Status:** CR-001 Phase A (packaging, parts, packages, MCE), CR-001 Phase B (`PropertyResolver`,
list numbering `Emulator`, `RunFontSelector` and `IdentityPlusMapper`, held to docx4j's own
answers by the parity goldens, 62 since CR-007) and CR-002 phases B to I, the whole content API (`Body`,
`Paragraph`, `Range`, `Font`, `Table`, `InlinePicture`, `ContentControl` with `XmlMapping` and
the typed kinds, `Comment`, `TrackedChange`, `List` and `ListItem`, custom XML parts with XPath,
search, `replaceText`, `insertOoxml`, addresses, `outline`; the `Word` shim on `./office-js`) are
implemented; CR-002 phase A is the objects package's `builders/wml`. CR-007 (table conditions in
the `PropertyResolver`, the port of docx4j CR-030: `TableContext`, `CellContext`, the overloads
taking one, 62 parity goldens; and the content API's effective reads passing `Paragraph.cellContext`)
is implemented, released in 0.3.2. CR-002 section 41 (`styles.ensure` falling back to Word's built-ins
from docx4j's `KnownStyles.xml`; since section 70 a list style, `ListBullet` say, brings Word's list for it from docx4j's
`KnownNumbering.xml`, always at ids the document doesn't use, docx4j CR-103's rule, and `TOCHeading` keeps its `w:numId` 0; since section 72 a document's own built-in styles are used whatever their ids, German Word's `Standard` say, by docx4j's and docx4j-python's rule, and `styles.idFor` answers the document's id; since section 73 a bound control round more than one value's place, a table row, several cells, a table of several or other controls, is left as it is, both ways, with a note, and one round a cell is held to one paragraph, docx4j CR-106's and docx4j-python CR-049's rule and the portfolio's policy of 2026-12-30; since section 75 rich text bound by `w15:dataBinding` to text is held so too, no control goes in one bound to a value or is bound round another, and a check box is ticked for exactly `true` or `1`; since section 77 a bookmark, a comment's range or a permission round the text a fill replaces is kept round the value, as Word's refresh keeps it, and one on part of it goes whole, with a note; since section 78 `DatePickerContentControl.setDate` sets a date control's date, its text and its linked data together, since Word's save goes by the text; since section 79 accepting a deletion that holds a field's begin or end takes the whole field, and an inserted last paragraph rejected goes or stays, as Word 365 has both) and section 42 (columns added and removed in Word's three table layout
modes, held to Word 365's saves, checks 39 to 41) are implemented, released in 0.4.0 (2026-10-09).
So are CR-001 Phases C and D
(pptx and xlsx creation, `./node`, `clone()`; font discovery over private reads), CR-004 (the Excel
2010/2013 extension parts), CR-005 phase A (the FontoXPath engine) and its sections 8 and 9 (escaped
XHTML through the `html` module, and picture bindings; implemented 2026-10-08, released in 0.4.0) and its section 11 (Word fragments, the editor's
ED-005 proposal 46 parts 1 and 2: a control tagged `od:progid=Word.Document` and Word's `w15`-mapped rich text over Flat OPC filled
as Word 365 resolves docx4j's altChunk, styles, lists, notes and ids reconciled by Word's rule, or with that altChunk; implemented
2026-11-11, released in 0.8.0 (2026-11-11); its section 11.6, `insertOoxml` of a package reconciled by the same rule, held to Word's own insertOoxml), and CR-006 (`selectObjects` and
`Body.select`, XPath over the tree, held to docx4j by 62 XPath goldens, one per fixture). CR-008 phase 1 (docx4j CR-034's colour merge rules in the
catalogue, 2026-10-12) and CR-010 (every branch of `mc:AlternateContent` kept on load) are released in
0.5.0 (2026-10-19), with the rest the CR index (`docs/change-requests/README.md`) lists for it.
CR-011 (every story's tracked changes in one listing, and filters on it and the resolve-all verbs,
docx4j CR-043's, held to its answers by 96 revisions goldens) is implemented, released in 0.6.0 (2026-10-25). So
are CR-002 section 54 (docx4j CR-043 section 15: a comment whose range a resolution empties goes
whole wherever its markers were, and the comment parts with the last, as Word 365 does; the
revisions goldens record each resolution's comments since) and CR-012's phases 0 to 3 (the text model's conformance suite and agreement test, copied from
docx4j into `test/text-extraction/` with their runners; REQ-510's level owner in the `Emulator`; the
plain-text model, `Texts.of` and the block model in `src/model/text/`; Markdown, `MarkdownExporter`, docx4j's
byte for byte; 786 suite rows passing and the agreement test's 588 comparisons agreeing; phase 4, the readers:
`Paragraph.text` and `search` in Office JS's characters and rules in Word's default view, held to Word 365's checks 48,
48b and 51, a kept branch's text read and edited (ED-009), text boxes at `textbox:` addresses read-only, `outline()` on the
model and async, and per block under a context, section 17.13's `{ blocks }`; phase 6, the block-model parity goldens:
282 text goldens from docx4j 17.3.4's `Texts.of`, four readings each, at zero differences outside what phase 5 and REQ-303
govern), and CR-013, all four phases
(`mc:AlternateContent` at block, row and cell level: docx4j's `mc-fun` probes in `test/mc-fun/`, the walker audit, the
text model's rows and cells in the selected branch, `mcePreprocess: true` over the readers' set; the content API's readers and
the tracked-change listing in the selected branch, a view in a branch read-only; the mutators in every branch, a listed
change's twins resolved with it, as docx4j's), and CR-014's phases 0 to 2 (ranges across paragraphs, as Office JS's: checks
52 and 53 run in Word 365; one `Range` with two ends, its reads and its writes held to Word's runs and saves through the
Word shim; phase 3's comments, `^p` and controls too, held to checks 52 and 54), and CR-008 phase 2 (docx4j's colour resolver,
`org.docx4j.model.color`, in `src/model/color/`: every probe held to docx4j's own tallies; `Font.color` reads a theme colour
as Word draws it). CR-015 (run properties read as Word 365 reads them: on/off, enumerations, colours; docx4j CR-060 and
CR-061) is implemented, released in 0.6.0, on objects 0.5.0 (its CR-013 A to C), and held to Word 365's check 60, where Office JS
differed only in Word's green highlight until objects 0.6.0 took Word's palette (its CR-014: checks 60 to 62 now Office JS's throughout). CR-017 (an integer
attribute value Word 365 reads differently reported on load and on save, never rewritten; docx4j CR-065 and CR-066, the objects package's CR-015 and CR-016) is
implemented, P1 to P3, released in 0.7.0 (2026-11-09), with CR-002 section 65 (the measurement setters refusing past Word's storage, check 71; the spacing, line, list and font setters at Word's own
limits below it, and `lineSpacing` writing Word's auto rule, check 71b, section 65.9) and its section 65.3 (the setters' table the objects package's). So is CR-002 section 63
(writing into a control showing its placeholder as Word does, the placeholder no content, in Word's form, `w:placeholder` naming a glossary
entry, and in the bare form alike; placeholders written in Word's form, their entries in a glossary made on save; checks 63 to 67, check 63
run again with Design Mode off, since Design Mode changes what a write into a placeholder does). CR-016 (misplaced content refused before it reaches a saved file, docx4j CR-064's rules
in the objects package's CR-017: a save throws `MisplacedContentException` for a run in the body, a table in a paragraph, a string in a run, ..., unless `pkg.checkContentOnSave`
is off; `checkContent()` on request; a `target.misplaced` part warning per child read; check 72 for Word's repairs) is implemented, released in 0.7.0. CR-018 (dates in the package's zone, the portfolio's
date rule of 2026-10-28: `pkg.dateTimeZone` for every instant's wall clock, a comment stamped to the minute, Word's bound-date conversion and the
save's `dcterms` times as opt-ins) is implemented, released in 0.7.0. So is CR-020 (bound controls as Word repairs and formats
them, docx4j CR-058: a `w:storeItemID` naming no part bound to the part its XPath fits, docx4j's `StoreItemResolver`, by every
reader and the bind, which writes the part's ID back as Word's save does; `XmlMapping.isMapped` as Office JS reports it; a bound
date's `am/pm` and the document's default language; held to Word 365's saves and checks 73 and 73b). So is CR-021 (a `w:br` outside a
`w:r` read as Word reads it, docx4j CR-073's three rules as a DOM pass ahead of the package's hook, `br.outside_run` on the part; held
to Word 365's saves of docx4j's thirteen probes; check 72's 72e and 72j now read and saved as Word saves them). So is CR-024 (a package holding two entries of one name, or more than one officeDocument relationship, refused, WD REQ-206; `repair: 'word'` as Word reads each, phase 2 in its section 9). So is CR-031 (the `repair` load option, WD REQ-207 and REQ-208: `refuse`, the default, `word` following Word's repairs, `all` adding this package's own; `duplicateEntries` folded into it, an `External` officeDocument relationship beside an internal one refused but at `all`, one alone refused as no main part, a relationships part in a wrong namespace read by local name under `word`, `repaired` on the package and the text model's metadata; README's "Repairs"). CR-032 (a relationships part that isn't well formed read as Word's repair reads it at every value of `repair`, docx4j CR-075 D5 and D6, released in its 17.3.6: the relationships before the break, `part.not_read` with the count kept, a part only a lost one named absent, `_rels/.rels` that lost the main part's relationship refused; a save refused unless `repair` is `word` or `all` or `checkLossOnSave` is off) is implemented, released in 0.8.0 (2026-11-11). CR-033 (a DOCTYPE read by this package, never by the platform's parser, per the portfolio's DTD handling policy: refused where ECMA-376 Part 2 forbids one, the content types and `_rels/.rels` at every value, a part's relationships part and the core properties read as Word repairs them under `repair: 'word'`; elsewhere internal entities expanded and attribute defaults applied within limits, nothing fetched, `xml.doctype`; an edited save writing every such part without it) is implemented, released in 0.8.0 (2026-11-11). CR-029 (an `mc:AlternateContent` that selects nothing, WD REQ-305 and REQ-306: `Requires` by URI over the 114 Word 365 understands, `mce.nothing_selected`, `mcePreprocess: true` removing such an element) is implemented, released in 0.7.0, on objects 0.8.0. So is CR-026 (an element the model has no place for no longer failing its part, WD REQ-308 to REQ-316, docx4j CR-076; held to Word 365's check 76, eleven rounds). So are CR-028's D10 and D11 (a main document part whose root isn't `w:document` read as a document, refused, or read as an empty document with `part.unexpected_root` and its writes refused, as Word 365 reads 39 files, WD REQ-318 to REQ-320), and its phase 2 (a child given more than once read as Word 365 reads it, WD REQ-322, through the objects package's 0.9.0, held to Word's saves of docx4j 17.3.6's 112 `repeated/` files; the `mc` root, phase 1, and D8 and D12 still open), released in 0.9.0 (2026-11-18), with CR-002 section 67 (Office JS `shadingColor` on `Table`, `TableRow` and `TableCell`, as Word 365 writes and reads it) and CR-005 section 10.2 (the picture placeholder exported, and a mapped picture control's picture fitted inside its box as Word 365 fits it) and CR-030 (a prefix in `mc:Ignorable` with no declaration read as naming nothing and said, `mce.undeclared_prefix`, WD REQ-323). So is CR-027 (`w:numId 0` clearing every inherited left, hanging and first-line indent, docx4j `9e3100351`). So is CR-034's phase 1 (an `mc:AlternateContent` in a `w:rPr` replaced on every read by the branch Word reads, docx4j CR-091 with its phase 3's repeats, a nested element's `Requires` decided where it was written, the resolving load's too; held to Word's saves of check 86, symex1 to symex4, mcvanish1 and reparts-w1 by both load routes; 2026-12-20). So are CR-038's phase 1 and the editor's helpers (tables that touch, docx4j CR-098's rule R3: a run of touching `w:tbl` elements Word reads as one is one `Table`, as Office JS lists it, formatted as one, `Body.tables` reaching into controls, `insertTable` as Word's; `joinTables`, `splitTableAt` and `deleteParagraphBetweenTables` writing Word's own forms for the editor; held to four Word rounds; 2026-12-22), its D16 (`outline()`'s `joinedTable`) and section 7.14 (`Table.style` reading the default table style as `Table Normal`, `insertTable` writing Office JS's Table Grid and `tblLook`, `headerRowCount` and `isHeader` reading the look's first row as Word does, held to the round `core-ts-header-rows`). So is CR-040 (Word's emoji, WD REQ-601's `w16se:symEx`, docx4j `e84af0b92`, `2238db2f2` and `d9ed3e000`: the character in the text model, the load pass's branch text and the tracked changes; Office JS's `12` for each in the Office JS readers, as `w:sym`'s `(`; the emoji one item to the writers; a deletion and its rejection renaming every branch; to `search` an emoji atomic, a hit taking its `12` whole or leaving it, and so a `Range`'s edge inside one widened to take it whole and an insertion point inside one refused, section 6.2's, docx4j-python's rules; held to the Office JS rounds `core-ts-emoji` and `core-ts-emoji-search`). So is CR-037's phase 1 (a binary part a relationship names and the container lacks read as absent at every value of `repair`, as Word 365 reads it, WD REQ-209's draft: `BinaryPart.absent`, `PartContentMissingException`, `package.missing_part`, a save leaving it out with its relationship and `Override` as read; XML or binary by the relationship's type alone, D10 (c); a missing XML part still refused, D2's section owed; held to checks 83 and 84 and to docx4j's inspector; 2026-12-23). So is CR-041 (a deletion inside an insertion in an equation, Word's `m:r/w:ins/w:del` and a structure's `m:ctrlPr/w:ins/w:del`, docx4j `28b5a4e91` and `c8c09a13d`: kept, listed apart, resolved and read as docx4j does, held to docx4j 17.3.10 and to Word's saves of the rounds mathrev-w1 and mathrev-w2; on objects 0.10.0, whose raise is CR-035 phase B's first item; 2026-12-23). So is CR-039's phase 1 (Word's defaults where a package states none, docx4j CR-085, its three style rules and its themeless script fonts; 2026-12-29). So is CR-035 (docx4j CR-089: a negative font size leaving the inherited one, a margin's `w:start` over its `w:left` and `w:end` over its `w:right`, `model/cellMargins.mts`, an unstated page margin 1440 in the text-width readers, `model/pageMargins.mts`, and a `value.refused` nobody measured Word to refuse, by `opc/refusedValues.mts`, held to the save's loss gate, `lastSave.lostValues`; 2026-12-30). So is CR-025 (what a read drops reported as `part.skipped`, a part read and not changed copied, a save that would lose such content refused unless `pkg.checkLossOnSave` is off), and CR-002 section 66 (a `w14:paraId` on every paragraph and row the API adds). So is CR-012
section 24 (docx4j CR-069, released in 17.3.5: `w:caps` in capitals by the run's language through `CaseMapping`'s generated
Unicode 15.0 table, the block model's `caps`, `smallCaps`, `verticalAlignment` and `language`, a drop cap joined to its word,
`<sup>` and `<sub>` in Markdown, `strike` taking `w:dstrike`; the options `small_caps`, `drop_caps` and section 23.1's `profile`, its `word-text` writing list labels since WD 0.75, its `comments` the one setting since WD 0.91, section 29, `include: comments` a deprecated spelling; section 24.8's `default_language`, WD 0.80's language of last resort for the capitals, `w:themeFontLang` no longer read for them), and section 28 (a styles, numbering, settings or properties part, or a custom XML store, that cannot be read read as absent, with `part.not_read` where the reading needs it, through `PropertyResolver.create`'s `onUnreadable`; Word's default list, with `part.absent`, where the numbering part is absent or unreadable; the content API's refusal kept, but for resolve-all since section 31), and section 23.7 (REQ-702's date form, docx4j's `RevisionDates`: a revision's or comment's date as the author's local time with the offset `dateUtc` gives, its stored `Z` never written),
with the suite copied at the 17.3.5 release (its `dpp/` rows, Word's 22 text saves among them) and the text goldens recut from it (from 17.3.6 since CR-001 section 27); the suite is at the 17.3.7 release since CR-036 phase 0 (CR-012 section 30: cases 83 to 85, `broken-part/`, `part-not-read/` and `compact/`), and at docx4j `9296d18b0` (unreleased, `VERSION_17_3_8`) since CR-036 section 5.4, which changed only `INSPECTION.md`'s Properties and the oracle, and at `4a59d6fe9` since CR-036 section 5.6 (docx4j CR-050 phase 7's font tests and the SYMBOL text; again only `INSPECTION.md` and the oracle), and CR-012 section 31 ports docx4j's `PartNotReadTest`, claims three of `broken-part/`'s labels (`WD 0.69 (c)`, `WD 0.73 (rels)`, `WD 0.72 (2)`) and has `acceptAllRevisions` and `rejectAllRevisions` read a package whose styles or numbering part cannot be read, as docx4j's do, which the rest of the content API still refuses (`unreadablePartOf`, `resolvableBody`), and at `0a0b8e703` since CR-012 section 33 (2026-12-29, docx4j CR-046 section 12, WD 0.111 and 0.112: list labels in the text by default, a font bullet `•`, by the instance's level with its override; struck text between `~~` in plain text too, `TextRun.struck`, the option `struck: mark | asis`; the original view reading what `w:rPrChange` and `w:pPrChange` recorded, as Reject All leaves it, and joined text in the style it joins; `{ list_labels: false, struck: 'asis' }` is the text until 0.9.0). CR-012 section 34 (2026-12-29): `Body.listLabels()` and `ListItem.listString` don't count a paragraph whose mark is `w:del` or `w:moveFrom`, and give it its level's first number, as Office JS does (the Word round `core-ts-delcount-labels`); Markdown writes a list label in a table cell; and section 35 (docx4j `b07c6ff2e`, WD 0.113): the text model's `markup` view has two counts, `Emulator.getShownNumber` over `NumberingState.original`, a deleted or moved-away paragraph's number in the original and any other's accepted, as Word prints them. Section 27 (2026-12-30, docx4j `4f78b9c15`, its CR-072 and CR-106, the portfolio's policy): the text model reads a control linked to data as Word shows it, whatever its type, a repeating section with an item for each node; one round more than one value's place as stored, or at `repair: 'word'` as Word's repair leaves it, which the fill and the save don't do yet (rules 5 and 5a); and `DefaultXPathEngine` walks a plain path itself, the `xpath` package's cost there being the square of a table's rows. Section 36 (2026-12-30, docx4j `4f78b9c15`): phase 5's parts nothing blocks: `fields: update` (REQ-506, `src/model/fields/`), equations as LaTeX (REQ-604, `src/model/math/`), SmartArt (REQ-511) and plain-text, .docx and Flat OPC chunks (REQ-513) at their place, `outline()` leaving both out; a field whose story doesn't hold its end is no field in any reading, and its code and what follows are text, as Word 365 shows them (section 36.9, 2026-12-31, docx4j `9b5305623`; the round `core-ts-field-no-end`), with `field.no_end`, this package's own warning; and one that ends in a simple field's content that isn't read hides nothing after it (section 36.10, `Extractor.passBy`, docx4j `dda8617fd`); and the accepted and original views have what is tracked inside a field that was itself inserted (section 36.11, `Listing.after`, docx4j `13d714914`); charts wait on CR-009, `embedded: true` on section 22's D2 and D3 and still refused; and section 39 (2027-01-02: WD 0.117 REQ-529, docx4j `e50b3c88e`): `field.error_result` where a field's result in the text is one of Word's error messages (`fieldErrors.mts`, 18 languages), and `field.differs_from_word` under `fields: update` where Word shows an error and a value is computed (`FieldContext.wordShows`). CR-036 (the inspector, WD section 9, a port of docx4j 17.3.7's CR-050) is in progress (its properties through the `PropertyResolver` with the cell context since section 5.4, following docx4j `99112e16c`; the text model reading a cell in its table context since CR-012 section 32, the same commit's other half): phase 1, `Inspect.of` with the inventory and the payloads (what Office would run or fetch, the settings' kinds, the properties, custom XML, people, ink, unknown parts, chunks scanned for scripts and references, embedded packages one level down), is implemented, the table's 55 rows of its kinds docx4j's; and phase 2, every stored story before any selection (hidden, white and tiny text, the `chars.*` kinds, branches, unused stories, notes, comments, the glossary, fields, drawings, controls, revisions, collapsed headings, `value.out_of_range`) with each finding's address from the `Extractor`'s record, the table's 204 rows of every kind but phase 3's docx4j's field for field, seven addresses in a chart and embedded packages pending on CR-012's 5c and 5d (D7); and phase 3, an embedded face's kinds (`font.embedded`, `font.glyph_blank`, `font.glyph_mismatch`: docx4j's `InspectFace` ported at Java's int arithmetic, D4; the face tests over a Unicode 15.0 table, D12, and Adobe's glyph lists; docx4j CR-050 phase 7's four changes since section 5.6: the Persian fold, East Asian text in its `w:eastAsia` face by `RunFontSelector.isEastAsiaSlot`, U+F020 no blank, an Arabic letter's width untested) and a metafile's text (`image.metafile_text`: POI's framing and reading, D13; its code pages generated from JDK 21's charsets, D11), the table's 227 rows of any environment and an HTML reader absent docx4j's field for field, the reader held to docx4j's own readings of the suite's 21 faces and its 80 metafiles, the adapter claiming REQ-901, 902, 904 to 907 and 1204 (an address waiting on REQ-511 to 513 pending in the runner, WD 0.106); whether a finding is in an output judged by the formatting that output's view reads since section 5.7 (docx4j `15ce88760`, WD 0.114: text hidden with tracking on is `unseen` in the original view); the counts in `Texts.of` (phase 4) are not built. D9's condition for a release (phases 1 to 3 in) is met; the release is Jason's call. The editor's release requests are
CR-002 sections 22 to 30, reviewed in section 31. CR-042 (the portfolio's language policy)
has all four phases built (2027-01-01, released in 0.10.0 (2027-01-02): `pkg.defaultLanguage`; a month in the genitive only after its day; a styles part added to a
document with none holding only what is added, and Normal Table never as a base; `createPackage`'s `language`, `eastAsianLanguage` and `complexScriptLanguage`;
a field's `\*` switches in order and by its language, a Greek `w:caps` without accents, number words in English alone), and section 13 (2027-01-02: Word's own month and day names for 118 languages, in place of
the runtime's; its capitals; its number formats' rounding and errors; a `\#` after a `\*` an error; docx4j's `\* Caps` rule; and its section 13.6, the portfolio's policy of 2027-01-02: Word's choices are followed, but not its plain mistakes nor a loss of information,
each departure listed there and pinned in `word-names.test.mjs`, French accents and four Belarusian months among them), and section 14 (the same day: the names of Windows' other 456 languages and regions, a region Word doesn't know in its own language by Windows' table; every letter of Unicode 15.0 as Word changes it; `1er`, commas and hyphens by language; a text of several numbers in a number format worked out as a formula; the corrections to Word Jason approved, in section 13.6's table; Japanese dates and a `DOCPROPERTY` that is a date, its section 14.6; and section 14.7: such a property's day in `pkg.dateTimeZone` and, with no picture, in the document language's short date, a letter that is no part of a date itself, and a number format or a `\#` picture on any text as Word works it out, `fields/textWorth.mts`, one with no number left as it is, and section 14.8, a text that is a date and nothing else, which Word adds up: `isDate` in `fields/dates.mts`, docx4j's forms). Everything above dated
from 2026-11-19 to 2027-01-02 is released in 0.10.0 (2027-01-02), on objects 0.11.1. Each CR's last sections record decisions and
departures.

The dividing rule with the objects package: anything that needs only an object tree (helpers,
the `XmlUtils`-style facade, flat OPC typing) lives there; anything that needs parts or
relationships lives here. This package re-exports the objects facade so both read the same
(its flat OPC `Part` type is renamed `FlatOpcPart`; `Part` here is the part class).

## Commands

```
npm ci              # fflate, typescript, xpath (dev; an optional peer for consumers), @docx4j/generated-objects-ts and @docx4j/jsonix, as locked in package-lock.json

npm run build       # tsc -p tsconfig.build.json: src/ -> dist/ (git-ignored)
npm run typecheck   # tsc --strict over src/ and test/*.ts, then typecheck:examples (skipLibCheck: fflate 0.8.3's typings need TS 5.7)
npm run typecheck:examples   # builds, then examples/office-addin's own tsconfig: the taskpane imports the package by name, resolved
                    # through exports to dist/*.d.mts (the Office globals are a local .d.ts, not @types/office-js)
npm test            # pretest regenerates src/office-js/supported.generated.mts; then build, the nodenext consumer check (test/nodenext), node --test test/*.test.mjs
                    # (a shell glob: Node 22 does not accept a directory, and Node 18 would also run test/helpers.mjs)
node --test test/roundtrip.test.mjs   # one file, after npm run build
node examples/node/report.mjs test/fixtures/loadAndSave.docx   # the examples run against dist/

npm run generate:fonts   # src/model/fonts/*.generated.mts from ../docx4j's font tables and themes; committed output
node scripts/generate-wml-names.mjs ../docx4j/xsd/wml/wml.xsd   # src/opc/repair/wmlNames.generated.mts, the schema's element names (CR-026); --check compares
node scripts/generate-word-integer-storage.mjs ../docx4j docx4j-17.3.7   # src/model/text/wordIntegerStorage.generated.mts, docx4j's
                    # word-integer-storage.tsv for the inspector's value.out_of_range (CR-036 phase 2); --check compares
node scripts/generate-glyph-names.mjs <glyphlist.txt> <zapfdingbats.txt> <agl-aglfn commit> [--xmlgraphics <jar>]
                    # src/model/text/glyphNames.generated.mts, Adobe's lists (BSD-3-Clause, agl-aglfn 4036a9c) for the face's
                    # glyph-name test (CR-036 phase 3); --xmlgraphics holds them to docx4j's xmlgraphics-commons; --check compares
node scripts/generate-unicode-letters.mjs <UnicodeData.txt> <Blocks.txt> 15.0.0   # src/model/text/unicodeLetters.generated.mts
                    # (CR-036 D12): categories, lowercase, names' first words; runs scripts/UnicodeLetters.java and holds every
                    # code point to the JDK on the PATH (21); --check compares
node scripts/generate-code-pages.mjs [--check]   # src/model/text/codePages.*.generated.mts (CR-036 D11), a metafile's code
                    # pages as JDK 21 decodes them (scripts/CodePages.java); --check needs a build and the JDK
node scripts/generate-windows-date-formats.mjs ../docx4j 4f78b9c15   # src/model/fields/windowsDateFormats.generated.mts, Windows'
                    # date forms and AM/PM of 574 cultures, docx4j's table (CR-012 section 36.4); --check compares
node scripts/generate-word-date-names.mjs   # src/model/fields/wordDateNames.generated.mts, Word's own month and day names and, for a region Word doesn't know, Windows' (CR-042 sections 13 and 14), from names.tsv, names-2.tsv and windows.tsv in test/language/names/; --check compares
node scripts/generate-case-mapping.mjs <UnicodeData.txt> 15.0.0   # src/model/text/caseMapping.generated.mts (CR-012 section 24.1);
                    # the file from unicode.org/Public/15.0.0/ucd/, its SHA-256 in the output's header; --check compares
```

Dependencies come from npm; `package-lock.json` is committed, and `npm update` then a lockfile commit
picks up newer versions. To try an unreleased change of the objects package, build it in
`../docx4j-generated-objects-ts` and run `npm install --no-save ../docx4j-generated-objects-ts` here (a
symlink; `npm ci` restores the locked version), but never release against it. CI
(`.github/workflows/test.yml`) runs `npm ci`, typecheck and test on Node 18, 20, 22. Releases publish to
npm from `.github/workflows/push-to-npm.yml` on a GitHub release (trusted publishing, tag = `package.json`
version); see `RELEASING.md`.
Tests import from `../dist/`, so build before running them by hand.
`test/nodenext/consumer.mts` (compile-only) imports each public entry point by the package's own name
under `module`/`moduleResolution: nodenext`, as a Node ES module consumer does; the repository's
tsconfigs use `bundler`, which accepts extensionless relative imports in the emitted declarations. Import
with the `.mjs` extension in `src/`. Its `@ts-expect-error` lines go unused, and fail, if an entry
point's types degrade to `any`.

## Architecture

Names follow `org.docx4j.openpackaging` and friends, so the docx4j Java source is the reference
for behaviour. Layout and `exports` subpaths:

```
src/xml/dom.mts   parse/serialize over Jsonix.DOM (typed since @docx4j/jsonix 3.2.1), text and base64 helpers; parseXml reads a DOCTYPE through doctype.mts first (CR-033)
src/xml/doctype.mts readDoctype: the DOCTYPE out of the text before any parser sees it, internal entities expanded and defaults applied within DOCTYPE_LIMITS, nothing fetched (CR-033)
src/opc/          PartName, ContentTypes, ContentTypeManager, PartStore/PartSink + Memory/Zip/FlatOpc, Load, Save, mce/, exceptions, skipped.mts (`part.skipped`, CR-025);
                  repair/breaks.mts: a w:br outside a w:r put in a run before unmarshalling, as Word reads it (CR-021);
                  repair/unknownElements.mts: an unknown w: element in a content host read through, ahead of that pass, by the schema's names in wmlNames.generated.mts (CR-026);
                  repair/mainRoot.mts: a main document part's root other than w:document, read, refused or read as empty, ahead of both (CR-028 D10 and D11);
                  mce/runProperties.mts: an mc:AlternateContent in a w:rPr replaced by the branch Word reads, first after the root's reading (CR-034);
                  mce/symEx.mts: a w16se:symEx's character (symExCharacter, symExText, isSymEx), the one rule the load pass, the text model and the content API share (CR-040);
                  xmlPartRelationships.mts: the relationship types whose part is XML (XML_PART_RELATIONSHIP_TYPES, CR-037 section 4.1.1), which decide whether a part the container lacks is refused or read as absent
src/parts/        Part, BinaryPart (+ImagePart, ...), XmlPart<T>, DefaultXmlPart (+CustomXmlDataStoragePart), RelationshipsPart,
                  Parts, Namespaces, PartRegistry; wml/ dml/ pml/ sml/ docProps/ customXml/ typed parts
src/packages/     OpcPackage, WordprocessingMLPackage (createPackage, default styles and theme, body, outline, paragraphAt, getPropertyResolver/getNumberingEmulator/refresh), PresentationMLPackage, SpreadsheetMLPackage, registry
src/model/properties/ PropertyResolver, the property catalogue (one entry per schema member) and the catalogue-driven half of StyleUtil (apply, applyStyleLevel and the toggle XOR, isEmpty, unset, hasDirectFormatting);
                  tableStyleConditions.mts (namespace TableStyleConditions; a `w:cnfStyle` with no `w:val` is absent, CR-007 section 9) and table.mts (TableContext, CellContext, TableContextTracker): a table style reaches a paragraph only through its CellContext (CR-007)
src/model/listnumbering/ definitions.mts (LevelDefinition, ListDefinition, NumberingDefinitions; a level with no `w:start` counts from 0, and 0 in letters, roman numerals and the other alphabets has no numeral, `w:isLgl` making every number of a label decimal but a `decimalZero` one, CR-001 sections 30, 31 and 33), state.mts (Counter, NumberingState, NumberingStates: one per story), formats.mts (the label formatters, and Word's custom formats by their `w:format`, `customFormatterFor`, CR-001 section 29), scriptFormats.mts (the formats of other scripts; every rule here and in formats.mts gives every label of Word's rounds core-ts-number-formats and core-ts-numfmt-2, its odd ones too, CR-001 sections 32 and 33), Emulator.mts
src/model/fonts/  RunFontSelector (the document font per code point), ThemeFonts, Mapper/IdentityPlusMapper/PhysicalFont/FontRegistry, FontFallback, fontsInUse; *.generated.mts from npm run generate:fonts
src/model/calendarText.mts  an XML calendar's lexical form, and zoneMinutes, the offset it states: the runtime gives an absent one as NaN, so never test `timezone` directly; clockMs its fields as a clock, undefined for a date that doesn't exist (2024-02-30, held as written since objects 0.11.1), so never hand its fields to `Date.UTC` directly (CR-018 section 7)
src/model/dateZone.mts  the package's time zone (CR-018): wallClockIn and instantOf over Intl, for a revision's or comment's w:date (Word's local wall clock labelled Z)
                  written and read in pkg.dateTimeZone, else the runtime's zone; assertTimeZone refuses a zone Intl doesn't know
src/model/letterCase.mts  capital and small letters by a language, as Word has them (CR-042 sections 12 to 14): upperCase (w:caps, and with `field` a field's `\* Upper`), lowerCase, titleCase, and upperOf, Unicode 15.0's simple mapping (the inspector's too, so Word's own letters go in capitalOf);
                  never the runtime's toUpperCase. Greek's rules are any `el`'s, and a Latin letter keeps the mark Word drops in `fr-FR` and `el-GR` (section 13.6)
src/model/language.mts  the language that stands in where a document names none (CR-042): DEFAULT_LANGUAGE and the BCP 47 grammar, for pkg.defaultLanguage and the text option default_language, which comes
                  over it for one reading (TextOptions.defaultLanguageFor); languageSlotsOf, what a new document's w:lang and w:themeFontLang say, by the portfolio's list of scripts (scriptSlotOf); never the machine's, so never call Intl without a locale. A date's month and day names are Word's own, fields/wordDateNames.generated.mts, written by fields/dates.mts's writeItems for a control and a field alike
src/model/wordIntegers.mts  the range Word 365 keeps as written in an integer attribute, from the objects table (keptRange; rangeOf from the entry a report names,
                  since objects 0.7.0): one source for the setters' guards and the value.out_of_range warnings (CR-017, CR-002 section 65.3)
src/model/color/  docx4j's org.docx4j.model.color (CR-008 phase 2): ResolvedColor, ThemeColors (ofTheme sync; `await ThemeColors.of(pkg or part)`,
                  forChart; a themeless package the bundled theme pkg.fonts.defaultTheme names), WordColors (of, ofBorder, ofUnderline, fill, pattern;
                  normalise and stated, docx4j CR-060's, over the objects package's wordColor: a value read as Word reads it, CR-015),
                  DrawingMLColors (transforms in document order, style references), SpreadsheetColors, StyleFill; ColorMath is docx4j's arithmetic
                  in its order (the luminance rounding depends on it); PropertyResolver.getThemeColors() and resolveColor/resolveFill/... use them
src/model/content/ the content API in Office JS shapes: Section (getHeader, getFooter and pageSetup over packages/sections.mts, after `await pkg.getSections()`: an inheriting section's write goes to the earlier section's header, one no section has is made in the first and saved once written to; held to Word's round core-ts-headers, CR-002 section 69; isHeaderLinked and unlinkHeader, and the footers', Word's Link to Previous, a copy of the header shown, section 71), Body, Paragraph, Range (+hyperlink; two ends since CR-014 phase 1, story.mts its story's layout, spanEdits.mts its writes across paragraphs), Font, Table (+TableRow, TableCell; columns added and removed in Word's three layout modes, tableColumns.mts, CR-002 section 42; `shadingColor` on all three as Word 365 writes and reads it, tableShading.mts, CR-002 section 67: a clear, which Word fails on (WD-004), takes the cells' own shading away, and a tracked write records only what changes; over several `w:tbl` elements Word joins, CR-038 D1 (b), `parts`, its `element` the first part's), InlinePicture, ContentControl, Comment, TrackedChange, List (+ListItem; labels from the Emulator, one story walk per read or Body.listLabels() for all; NumberingFacade is pkg.numbering, the definition verbs without a paragraph), search;
                  ooxml.mts is insertOoxml/insertXml (flat OPC in, referenced parts copied; a package's styles, lists and notes reconciled as Word 365's insertOoxml does, through fragments.mts's insertedContentOf, CR-005 section 11.6, and placed as Word places it, spanEdits.mts's placeBlocksAt: one paragraph inline, else the paragraph split, the package's first paragraph taking what comes before in its own properties and its last what follows in the paragraph's, section 11.7); comments.mts the comment plumbing (parts side in parts/wml/comments.mts);
                  tree.mts is the paragraph text model (segmentsOf in Office JS's characters, childrenOf; runItemsOf is re-exported from builders/wml); fragments, run mapping and traversal come from the objects package's builders/wml;
                  officeText.mts writes Office JS's characters back as the elements they read as (CR-002 section 60: officeItems, dropExcluded, forWriter);
                  touchingTables.mts is CR-038's rule R3 (docx4j CR-098; apartBecause, tableRunsOf, tableRunOf, the default table style in
                  every load state, cellContextIn: the content API's cell contexts over a joined table, D7), which Table, Body.tables and the
                  effective reads take; tableJoin.mts the editor's helpers (joinTables, splitTable/splitTableAt, deleteParagraphBetweenTables:
                  Word's save forms, section 7.11), tree functions the content API never calls (D4 (a)); `outline()`'s entries stay one per `w:tbl`, each part of a joined
                  table naming it by its first part's address, `joinedTable` (D16 (b), `model/text/outline.mts`);
                  tableRules.mts is docx4j's TableRules (endsWithParagraph, endWithParagraph: a cell ends with a paragraph as Word reads it), which
                  Body.insertElement, clear, Paragraph.delete, ContentControl.delete and the XHTML pass keep, as Word keeps a cell's last paragraph (CR-002 section 55);
                  textBoxes.mts numbers a paragraph's text boxes as the text model does (`textbox:N`); outline.mts is the registry the text model's outline reader joins (model/text/outline.mts; Body can't import the text model);
                  boundShapes.mts is what a bound control is round (CR-002 section 73, the portfolio's docs/bound_controls_round_more_than_one_value.md): leftShapeOf (more than one value's place: left alone both ways, with a note), valueCellOf (the one cell that is one), isPositionCondition (`od:RptPosCon`: no value, never filled or read back), valueControlOf and isValueControl (Word holds
                  it to one paragraph and reads it as plain text: a bound block control, or one round one cell or a table of one), heldControlOf (those, a bound list, date or check box, and rich text bound by `w15:dataBinding` to text, isW15BoundToText, section 75), refuseNestedControl's valueBoundAround and holdsControl (no control goes in one bound to a value, `ContentControl.mts`; at the edge of a run-level one it goes beside it, `Paragraph.insertItemsAt`), replacedInPlace (what `cell.value` and a body's Replace write in place), boundControlsAround
                  (whose nodes a write syncs, `Paragraph.syncBoundNodes`), cutToValuePlace (the fill's cut to the first paragraph, its note from the `Cut`); any new write route in a cell or a control goes through these;
                  markers.mts is what happens to the paired markers among the text `setBoundContent` or the cut replaces (CR-002 section 77, Word's round cr049-e): liftMarkers (a pair round all of it, or reaching out of it, goes
                  outside, where Word's save has it; one on part of it goes whole, a comment with its entry, returned in words for `notes`), showsWithMarkers (plain text showing the value already is left where a marker stands in it),
                  indexBeside, TRACKED_HOLDER_MARKER;
                  placeholders.mts is a placeholder's form (`w:placeholder`) and the glossary's entries, `pkg.glossaryEntries`, read privately and written on save
                  (CR-002 section 63, D8 and D9); a text write into a control showing its placeholder, by any route, goes through `ContentControl.writePlaceholder`;
                  wordRange.mts holds every measurement setter to the range Word 365 stores its attribute in (`withinWord`, `WORD_STORAGE`:
                  16 bits, signed or unsigned per attribute, each row the objects package's `WORD_INTEGER_STORAGE` entry through model/wordIntegers.mts's
                  `keptRange`, narrowed only by the setter's stated policy, CR-002 section 65.3: Word's own limits for spacing, line, list indent and
                  font size, check 71b, section 65.9; past it `InvalidArgument`, CR-002 section 65);
                  binder.mts records which object each element of a marshalled snapshot came from (CR-006: XmlPart.selectObjects, pkg.selectObjects, Body.select); stylesFacade.mts is pkg.styles, over builtInStyles.mts
                  (the definitions there are to add; ownVersionOf, which of a document's styles is Word's built-in, by w:type and w:name, never the id alone; planStyles, what to add, which the comment parts use too: CR-002 section 72)
src/model/customxml/ CustomXmlPart/CustomXmlNode over the custom XML DOM parts, XPathEngine (native document.evaluate, else the optional xpath package; await pkg.customXmlParts.load() once),
                  xpath.mts's DefaultXPathEngine walks a plain path (`/ns0:a[1]/ns0:b[37]/@c`) itself, `selectPlainPath`, by case, the xpath package sorting a step's nodes again for every `[n]` and taking `Name` for `name` (CR-012 section 27.7),
                  FontoXPathEngine on ./xpath-fonto (optional peer fontoxpath) for the OpenDoPE xpath2 boolean mode, with booleanValue() over any engine (CR-005 phase A),
                  XmlMapping over w:dataBinding, the typed content-control kinds, insertContentControl, applyBindings/updateFromContentControls (docx4j BindingHandler);
                  storeItems.mts: the part a binding is evaluated against, docx4j's StoreItemResolver (CR-020): the part its w:storeItemID names, else the one
                  its XPath fits, as Word repairs it; every reader (the text model's boundValue, XmlMapping, the od:xpath passes) and the bind go through it;
                  opendope.mts (the tag's parameters, the XPaths part's entries), xhtml.mts and pictures.mts: the tag-bound passes, od:ContentType=application/xhtml+xml and od:Handler=picture (CR-005 sections 8 and 9; a mapped picture control's node picture fitted inside the drawing's box as Word 365 fits it, CR-005 section 10.2's E1, held to test/picture-fit/; one holding text or nothing filled where Word leaves it, E2, a recorded difference);
                  fragments.mts: Word fragments, od:progid=Word.Document and Word's w15-mapped rich text over Flat OPC, last of the passes (CR-005 section 11), over content/fragments.mts's importFlatOpc (Word's reconciliation: styles by id, each list a new definition, notes copied, ids fresh where they collide, keepSourceFormatting); picturePlaceholder.mts: Word's form for a picture control whose node is empty, the flag and docx4j's placeholder picture 1270000 EMU square (CR-005 section 10; `showPicturePlaceholder` and the two constants exported since section 10.2)
src/model/content/tracking.mts, TrackedChange.mts: change tracking (pkg.changeTrackingMode; revision markup written by the paragraph primitives so every caller inherits it);
                  pkg.getAllTrackedChanges(filter?) lists every story in docx4j's order, TrackedChange.kind/part/pieces are docx4j's, and trackedChangeFilter.mts
                  is the filter (docx4j's TrackedChangeFilter, or a function) the listing, acceptAllRevisions/rejectAllRevisions and Body.acceptAll/rejectAll take (CR-011);
                  tableRevisions.mts: a table's property revisions, listed as one change and resolved as Word does (CR-002 section 35);
                  partlyDeletedFields.mts: docx4j's PartlyDeletedField, the field with its begin or end in a w:del and what goes with it (finding only; TrackedChange.mts takes it out, every field over paragraphs
                  found before any is removed, acceptFieldsOverParagraphs; ResolvedView.mts and the text model's markup view read by it; one whose ends are in different containers is left, CR-002 section 79.1);
                  settleEndParagraph and ResolvedView.planEnd judge an inserted last paragraph once the rest is resolved (section 79.2)
src/model/fields/  fields: update (CR-012 section 36.4), internal, docx4j's org.docx4j.model.fields by its text model's rules: computeField.mts the
                  table of evaluators (a field not in it keeps its stored result), FieldContext.mts what they ask for and the counters and
                  bookmarks read so far (state, restore, fork: a block-wise reading's), Formula, Conditional, textWorth.mts (`worthOf`, the number Word works out of any text, for `\*` and `\#` alike), formattingSwitches (each `\*` in order, a number format on the field's own number; a number in words in another language than English keeps the stored result), dates (names
                  Word's own, wordDateNames.generated.mts, else Intl's by localeOf, never the host's language), eastAsianDates (a picture's Japanese parts, `ggge年`, `aaa`, in any language, for fields and controls alike), mainStory.mts (list numbers, NOTEREF's, the word counts; noEnds, the fields a story doesn't end, section 36.9),
                  javaText.mts Java's trim, digits and rounding
src/model/math/   OmmlToLatex (CR-012 section 36.1), docx4j's; an equation outside its subset throws OmmlMathException, written as its text
src/model/text/   the text model (CR-012, docx4j's org.docx4j.model.text): Texts.of (a package, a story part, content in a package; ofResolved, the copy route),
                  TextContext (note numbers, numbering states, plans, made once by Texts.contextOf over PackageTrees, every story read with readContents),
                  TextOptions keyed by the specification's option names, the block model (TextResult, TextBlock, TextRun, ...: docx4j's enum names as strings),
                  Extractor (the walk: selectedBranchOf's branch, the view through content/ResolvedView.mts, scope, characters; a drop cap's frame
                  joined to the paragraph next, section 24.3; a paragraph in a table cell resolved with its CellContext, a CellFrame per story,
                  section 32, docx4j 99112e16c), PlainText; each TextRun's officeOffset is where its text lies in Paragraph.text (REQ-202's
                  emulated-API exemption; a joined drop cap's merged run has none). The Office JS readers keep Office JS's text (D2).
                  Section 36: drawings.mts (SmartArt's lines) and altChunks.mts (a chunk's lines or package), read before the synchronous walk by
                  PackageTrees.prepare; a chunk's package read by Extractor.nested at `<address>/altchunk:0/`; TextContext.fieldsOver the first
                  reading fields are computed over, one for a context and its siblings
                  CaseMapping (section 24): w:caps written in capitals by the run's language, over model/letterCase.mts; the block model keeps the stored text, the writers (PlainText, WmlToMarkdown) map it
                  A control linked to data (section 27): boundValues.mts is the value as shown, by the control's type (docx4j's BoundValues), linkedPlace.mts what the control is round (its LinkedPlace,
                  the reading's leftShapeOf), Extractor.bound and boundParagraph the reading, BoundPlace a table's one cell, `repeated` a repeating section's items, their XPaths rewritten by
                  customxml/repeatXPath.mts and bounded by REPEAT_BUDGET; InspectWalk.loadBindings goes by the same rules, so a change to one is a change to both
                  MarkdownExporter (export, blocks: a block's Markdown each; a link whose scheme LinkTargets.isSafe refuses, its character references decoded too, written as its text, CR-012 sections 21 and 21.2) over WmlToMarkdown, docx4j-markdown's, which builds a Markdown tree that
                  commonmark.mts, a port of commonmark-java's Markdown renderer (its BSD notice kept), writes as docx4j writes it (CR-012 phase 3)
                  Inspect.mts and its Inspect*.mts: the inspector (CR-036, docx4j's Inspect* classes, CR-050): Inspect.of(pkg) over InspectPackage (TextPackage with
                  its parts and relationships; the main part's contents only through getMainDocumentPart(), so the editor's view passes, D2), read-only (every part
                  through readContents()/readTypedElement(), a DOM part parsed unadopted); InspectXml marshals a typed part to a snapshot with normalising off and
                  no report callbacks, each element linked by onElement (D3), paths under WD Table 9.1's prefixes; InspectStore is docx4j's InspectPackage;
                  InspectWalk the walk (active kinds first; every stored story before selection, a run's, mark's and paragraph's properties the
                  PropertyResolver's with the cell context, each marshalled once by the runtime's own marshaller and read as the one layer, colours
                  and theme fonts as Word draws them, the styles DOM's layering only as a fallback, section 5.4, docx4j 99112e16c; the settings';
                  the inventory, chunks, embedded packages one level down); InspectRanges value.out_of_range
                  by docx4j's word-integer-storage.tsv (wordIntegerStorage.generated.mts, held to the objects table by test/inspect-ranges.test.mjs);
                  InspectImages an SVG's text and a metafile's text records (POI's framing and reading, D13), decoded by codePages.mts (JDK 21's
                  charsets as generated tables, codePages.*.generated.mts, each imported when a record first needs it; UTF-16LE by hand, as Java
                  decodes it; D11); InspectFace an embedded face (docx4j's, its 32-bit reads signed and its sums wrapping, as Java's; D4) and
                  InspectGlyphs its tests (mismatch, named(): unicodeLetters.generated.mts, Unicode 15.0 held to JDK 21, D12; glyphNames.generated.mts,
                  Adobe's AGL and Zapf Dingbats lists), both imported only with a package's first face; InspectAddresses each finding's address (D7): one text-model reading per reveal over the inspection's
                  own trees (PackageTrees.read's internal contentsOf), the Extractor's internal `sources` record (docx4j's), an element's or its
                  nearest recorded relative's block; InspectPayloads the tag scanner (no HTML reader, D6), MHT, and a zip's bytes counted as fflate's
                  Unzip inflates it; InspectRun REQ-907's budgets; a part a resolving load took mc:AlternateContent out of is skipped, `mce.resolved` (D10)
src/office-js/    the Word shim (Word.run(pkg, fn), context.sync, proxies throwing NotSupportedError, enums, Word.supported) and toApiScript; exported only from ./office-js.
                  supported.generated.mts is written by scripts/generate-supported.mjs from test/office-js-subset.ts (npm run generate; pretest runs it): commit it with every subset change
src/index.mts     re-exports all of the above plus the objects facade
platform-tests-adapter/ (CR-023; not published) run-adapter.mjs, this package's adapter for open-agreements/docx-platform-tests (protocol 1), and measure.mjs, an evaluator of our own that reads a clone of the
                  suite as data and runs nothing in it: `node platform-tests-adapter/measure.mjs <clone>`; the clone at ~/git/untrusted is untrusted code, and its runner needs Jason's word
```

Key mechanics:

- **Untouched parts round-trip byte for byte.** A package keeps its `sourcePartStore`; on save,
  only relationships parts and `XmlPart`s that were unmarshalled (or had contents/bytes set) are
  re-marshalled, everything else is copied from the source. Do not call `getContents()` on a
  part unless the caller asked for its contents. `[Content_Types].xml` is always regenerated.
- **Run properties are read and written as Word 365 reads them** (CR-015). The objects facade reads an attribute value
  its type refuses by Word's rule rather than failing the part (on/off on unless exactly `false`, `off` or `0`; an
  enumeration value outside its list dropped; `w:u`'s on/off words `none`), and each such value is a `ValueKeptWarning`
  on the part's `warnings`. A marshal writes run properties in their normal form (objects CR-013 phase C, docx4j CR-061's
  rule: colours upper-case `RRGGBB`, a rejected text colour left out, what Word repairs left out), unless
  `pkg.normaliseOnSave` (else the objects package's `setNormaliseOnSave`) is false; `pkg.lastSave.normalised` lists what
  the last save rewrote. Only an unmarshalled part is marshalled, so an untouched part is still copied byte for byte.
- **An integer attribute value past what Word 365 stores is reported, never rewritten** (CR-017; the objects package's
  `onOutOfRange`, its CR-016, over docx4j CR-066's rounds 5 and 6). Word keeps each such attribute in a field of its binary
  format's width, 16 bits for most, and reads a value past it wrapped, sometimes then clamped, with no error: `w:ind
  w:left="7205001"` opens as -3959. On load each one is a `ValueOutOfRangeWarning` on the part (`value.out_of_range`, the
  code and fields shared with docx4j-python: `element`, `attribute`, `value`, `wordReads`, `storage`, `range`, and `readAs`
  or `rule` where the shared field's sign or a line rule moved it) and on save on `pkg.lastSave.outOfRange`, with its path;
  the tree, the readers and the save keep the value as written (E2), and a decimal reads truncated as Word reads it
  (`value.truncated`) or, in a form Word refuses a document for, dropped (`value.refused`; P1, the objects package's CR-015).
  The setters refuse such a value before it is written (CR-002 section 65), from the same table (`keptRange`).
- **A child its container never admits is refused at save** (CR-016; docx4j CR-064's rules in the objects facade, its CR-017,
  `onMisplaced` on read and on save: a run straight in the body, a table or a paragraph in a paragraph, a cell beside a
  table's rows, a string in a run, a name and value that disagree; never an allow-list). Only a part being marshalled is
  checked, so a document read and saved untouched is never refused. The save throws `MisplacedContentException` with every
  such child in the part (`findings`: `target.misplaced`, docx4j-python's code and fields, `path`, `holder`, `item`,
  `element`, `index`, `rule`, docx4j's message naming the fix) and writes nothing, unless `pkg.checkContentOnSave` is false,
  when the part is written as held and they go to `pkg.lastSave.misplaced`. `part.checkContent()` and `pkg.checkContent()`
  are the same walk on request, changing nothing (an untouched part read privately). On load each one is the same warning
  on the part (`line` and `column` in place of `path`; a string in a run, which the runtime drops, has `text`, and is the only
  notice of it). The builders (`p`, `r`, `tbl`, ...) refuse first. The facade's walk keys on the container's `TYPE_NAME`:
  `createPackage`'s document, body and `sectPr` carry theirs; since objects 0.8.0 a container built by hand without one is
  walked too. The gate: 806 corpus files save under the check unrefused.
- **What a read drops is reported, and a save doesn't lose it unasked** (CR-025, the repair policy's P7). `XmlPart.unmarshal` passes the runtime's three `onUnexpected*` callbacks, and each item is a `ContentSkippedWarning` (`part.skipped`, `src/opc/skipped.mts`) on the part and on `pkg.warnings`: `kind`, `name`, `parentName`, `parentClass`, `path`, `ignorable`, `line`, `column`. The callbacks stay at that one call, since a drop is sometimes the mechanism (`recordPPrChange`'s deep copy), and CR-021's pass reports what it removes with all it holds. A string CR-016 reports as misplaced isn't reported twice. On save, before anything is written, `Saver.settleLosses` walks the parts the save reaches: one holding skipped content that `isUnchangedSinceRead` finds unchanged (its source read again and the two marshalled alike) is copied byte for byte, with no normalising or checks (its source read again with the read's callbacks, section 9). One that changed is written without what Word's own save drops too, each item on `lastSave.dropped`, never refused; for the rest it throws `SaveLossException` (`save.content_lost`, `losses` naming every part and counting those), unless `pkg.checkLossOnSave` is false, when it's written without them and each goes on `lastSave.lost` (section 10). Each item's class is on it, `onSave` (`dropped` or `lost`), `measured` (the Word file or statement that decides it) and `namespace`: by its shape against check 76's files in `skipped.mts`, the read-through pass and CR-021's and CR-028's giving their own items' class; a shape nobody measured is lost (D15). An unmapped `w:` attribute is dropped (`76j`); the ones Word keeps, a protection element's ISO password and a `w:numFmt`'s `w:format`, the model holds since objects 0.11.0 (sections 11 to 13). `setContents` clears the part's warnings, so new contents are never refused, and that is how a caller mends a file; but a tree this part gave out by `readContents()` brings back what its read dropped, with the bytes it came from (`privateTrees`, section 15), since the editor and `NumberingDefinitionsPart.makeLive()` change such a tree and give it back. ONLYOFFICE's `pic:nvPr` in a `pic:nvPicPr` is dropped, not lost (section 16). A relationships part in another namespace, or in none, on its root or on any `Relationship`, is refused at the read (`RelationshipsNamespaceException`, `package.relationships_namespace`, CR-025 section 8), since the runtime would drop each such `Relationship` and the part it names; under `repair: 'word'` it's read by local name instead, as Word's repair reads it, a `package.relationships_namespace` warning on the part (`pkg.relationshipsNamespaces`) and a save in the right namespace (`RelationshipsPart.readsByLocalName`, CR-031 section 2.3); what else a relationships part's read drops is on `pkg.warnings`, outside the gate. `clone()` goes through a save, so it's refused too. A single-valued child given twice is read as Word reads it, by the objects package's CR-022 (0.9.0; CR-028 phase 2): `w:body` and `w:sdtContent` joined, `w:pPr`, `w:rPr`, `w:sectPr` and `w:tblPr` merged, only the first copy's header and footer references kept. Nothing is lost, so nothing goes to the gate, and nothing is said yet (CR-028 D8). Nothing here passes its own `onOverwrittenElement`; a read that did would have to call `wordOverwritten` in the read and in `isUnchangedSinceRead`'s re-read alike.
- **An element the model has no place for doesn't fail its part** (CR-026, docx4j CR-076, WD REQ-308 to REQ-316, check 76). Where it used to fail
  the part, in 20 of the 32 hosts tried, the runtime skips it and reports it, `part.skipped` through `onUnexpectedElement` (route B, jsonix-CR-015). An unknown `w:`
  element in one of the twenty hosts measured is read through first, as Word reads it: `readThroughUnknownElements`, a DOM pass in `XmlPart.preprocess` ahead of
  CR-021's, takes its tags and keeps what it holds, a run in one in a `w:pPr` going to the head of the paragraph and a `w:p` in one, last in a `w:p` with a run before it,
  ending that paragraph. `insertOoxml` refuses a fragment holding such an element, on both routes (D12). 78 of check 76's 79 saved sources read with Word's text;
  `76t71`, in a `w:hyperlink`, is the known difference.
- **A main document part's root is read as Word 365 reads it** (CR-028 D10 and D11, WD REQ-318 to REQ-320, docx4j CR-079). `readMainPartRoot`,
  run by `MainDocumentPart` through `XmlPart.readRoot` ahead of every other pass: a root Word reads (`w:body`, `w:p`, `w:sdtContent`,
  a block `w:sdt`, an unknown `w:` element holding block content) becomes a `w:document` holding a `w:body`, the root's declarations
  and `mc:` attributes on it, a `w:sectPr` standing in an unknown root going as `part.skipped`; a root Word refuses (`w:footnotes`,
  `w:endnotes`, `w:tc`, `w:txbxContent`, an unknown root holding a `w:document` or a run, ...) throws `PartUnmarshalException`
  at the read; any other (`w:hdr`, `w:styles`, a root in a namespace its `mc:Ignorable` names, ...) reads as an empty document with
  `part.unexpected_root` on the part and in the text model, the root a `part.skipped` so a save copies the part as written,
  `MainDocumentPart.unexpectedRoot` naming it and `body` refusing it. A `w:document` passes untouched. An `mc:AlternateContent` root (REQ-317,
  CR-028's rest) is left whole, by a resolving load too, and `body` refuses it, since its branch isn't read as the document and a write would go nowhere.
- **A relationships part that isn't well formed is read short, as Word's repair reads it** (CR-032, docx4j CR-075 D5 and D6), at
  every value of `repair`: `XmlPart.parse` hands a part that won't parse to `readMalformed`, which only `RelationshipsPart`
  overrides, through `src/opc/repair/relationshipsBeforeTheBreak.mts` (the longest cut after a child of the root that parses, the
  parser deciding, never the scan). Each whole `Relationship` before the break is kept, in the right namespace; `part.not_read` on
  the part (`pkg.relationshipsNotRead`, the text model's warning, the count its detail); the lost parts' Overrides go. `_rels/.rels`
  without the main part's relationship among those kept is refused at the load. `Saver.settleLosses` refuses the save
  (`SaveLossException`, a `relationships` loss) unless the load's `repair` is `'word'` or `'all'` or `checkLossOnSave` is off;
  `lastSave.relationshipsNotRead` lists what it wrote so. `clone()` is refused with it. What breaks a part is xmldom's: it reads
  through an undefined entity, an unquoted value or a lone `&`, where docx4j's StAX stops.
- **A DOCTYPE is read by this package, never by the platform's parser** (CR-033, the portfolio's `docs/dtd_handling_policy.md`).
  `parseXml` hands every text to `readDoctype` first: the DOCTYPE comes out, its internal entities are expanded (content and
  attribute values, not comments, PIs or CDATA) and its attribute defaults applied after the parse, within `DOCTYPE_LIMITS`
  (nesting 8, 10,000 references, 1 MiB of replacement text a part; past one, or a recursive entity, `Malformed XML`), and
  nothing outside the text is ever read (an external subset named and left, an external entity read as nothing, declarations
  after a parameter entity reference not processed). So Node and a browser read alike. Where ECMA-376 Part 2 §6.2.5 forbids one
  (`[Content_Types].xml` and `/_rels/.rels` at every value; a part's relationships part, the core properties and a signature
  part unless `repair` is `'word'` or `'all'`) the load throws `DoctypeException` (`package.doctype`); under `'word'` the
  relationships part reads as none kept (CR-032's `part.not_read`, count 0), the core properties as absent, a signature as it is,
  and `pkg.repaired` is `'word'`. Elsewhere `xml.doctype` (`DoctypeWarning`, with Word's reading) is on the part. A save after an
  edit (`Saver.dropDoctypes`) writes every part whose source holds one afresh without it, a signature part excepted;
  `lastSave.doctypes` lists them. The text model's `doctype: 'word'` waits for the WD.
- **A `w:br` outside a `w:r` is read as Word 365 reads it** (CR-021, docx4j CR-073's rules from its `mc-preprocessor.xslt`).
  `repairBreaksOutsideRuns` runs in `XmlPart.preprocess` on every parse, ahead of the package's hook (and before it on
  `insertOoxml`'s fragment route): a break in a run container gets a run of its own, with the mark's run properties while no
  run precedes it in its paragraph; a `w:t`, `w:instrText`, `w:delText` or `w:delInstrText` holding elements (which the runtime
  refuses, failing the part) becomes its text and its breaks, a nested text element giving its text and any other `w:` element or one in a namespace Word doesn't know going with all it holds (check 76, CR-021 section 11, where docx4j gives its text); a break in `w:body` goes into the next paragraph. Each is decided
  on the tree as read. One `br.outside_run` warning a part, docx4j's counts; such a break is then no misplaced child. A clean
  part pays one walk (0.4% of a load); an untouched part is still copied byte for byte.
- **An `mc:AlternateContent` in run properties is read on every read as Word reads it** (CR-034, docx4j CR-091 and its phase 3).
  Word writes one on every run holding an emoji. `resolveRunPropertiesAlternateContent`, first in `XmlPart.preprocessed` after
  `readRoot` and first on `insertOoxml`'s fragment route, replaces each one whose parent is a `w:rPr` (any part, any branch) by
  its selected branch's children, nested ones resolved first. A property one element's content gives twice is put once at the
  later's place, a `w:rFonts` merged, which matters in a tracked original's list; outside one, a branch's `w:rFonts` takes what it
  lacks from one before the element. Every reader meets plain properties and a save writes them plainly; silent but for
  `mce.nothing_selected`, and not counted by `mceResolvedIn`. `w:rPr` is the one place resolved at the default load (CR-010
  phase 4 elsewhere). `readInPlace` records a moved Choice's required namespaces beside its `mc:Ignorable` lists, in `WeakMap`s
  every pass over a DOM shares, so a nested element is decided where it was written, by the resolving load too; a `Requires`
  prefix is read from the declarations themselves (`namespaceInScope`), since the objects package's `wml()` wrapper declares
  its prefixes with `setAttribute`, which xmldom's `lookupNamespaceURI` doesn't see.
- **Word's defaults stand in where a package states none** (CR-039, docx4j CR-085, `documentDefaults.mts`). Per element: with no
  `w:rPrDefault`, Word 365's run defaults (the minor theme fonts, 12 pt, kern 2); with no `w:pPrDefault`, after 160 and line 278
  auto; an element that is there, even empty, keeps the standard's (Times New Roman 10 pt, no spacing). Never read
  `w:docDefaults` or `w:default="1"` directly: `DocumentDefaults.of` and `defaultStyleIdsOf` are the rule (the default paragraph
  style is the marked one, else the one named Normal that isn't custom), and `PropertyResolver.paragraphStyleIdFor` gives the
  style a `w:pStyle` names, the default one where it names no paragraph style. A custom "Normal Table" applies as written, and
  a table resolving to no style in a package with no built-in one has 10-twip side margins. With no theme part, all four theme font slots are
  the bundled theme's, by `w:themeFontLang`; `pkg.fonts.defaultEastAsiaLanguage` (`ja-JP`) where that names no East Asian language.
- **Dates are in the package's zone** (CR-018, the portfolio's date rule, docx4j CR-067 D12). A revision's or a comment's `w:date`
  is Word's local wall-clock time labelled `Z`, the true UTC beside it in `dateUtc` (CR-002 section 29); "local" is
  `pkg.dateTimeZone` (an IANA id, the client's for this package, never saved; copied by `clone()`), else the runtime's zone,
  for every stamp written and every `w:date` without `dateUtc` read (`TrackedChange.date`, `Comment.creationDate`). Stamps
  are to the minute. A bound date is nominal (section 56) unless `pkg.boundDatesConvertedAsWord` asks for Word's conversion
  in that zone. A save leaves `dcterms` alone unless `pkg.writeTimesOnSave` (docx4j's `docx4j.dcterms.write`). The shim
  reads a date-only or offset-free `dcterms` value as UTC, as Word does (docx4j CR-067 section 12.2's probe).
- **A binary part the container lacks is read as absent** (CR-037, WD REQ-209's draft, docx4j `198f7b7ae` and `6c6952f8c`).
  `Loader.createPart` decides a missing part by its relationship's type alone (`isXmlPartRelationship`, D10 (c), as Word
  decides it in check 84): an XML one (a header, notes, styles, custom XML, the main part) is refused as before ("cannot
  find part"), until D2's own section; a binary one (an image, `Target="NULL"` too, a thumbnail, an OLE binary, an altChunk,
  any type no standard defines) is the registry's `BinaryPart` class, else a plain `BinaryPart`, marked absent at every value
  of `repair`, with no relationships part and no shortcut (the binary types' shortcuts are typed as XML parts). One
  `package.missing_part` a part name on `pkg.missingParts`, `pkg.warnings` and in the text model, its detail each relationship
  naming it; `repaired` doesn't count it. `getBytes()` throws `PartContentMissingException`, and every reader here takes an
  absent part as no part (`isAbsent`: `InlinePicture`, the picture pass, `insertOoxml`'s copy, which copies it as absent).
  A save doesn't write it (`lastSave.absent`) and writes its relationship and any `Override` as the package had them (D5, D9);
  `setBytes` makes it present.
- **Container is separate from package.** `PartStore` (load) and `PartSink<R>` (save) abstract
  zip (`fflate`; the central directory is parsed here, entries inflate lazily), flat OPC
  (`pkg:package`; content types are per part, so the store synthesises `[Content_Types].xml`),
  and memory. `OpcPackage.load` sniffs: string is flat OPC, bytes are a zip, else a store.
  Each store keys its entries as OPC part names, without case (`EntryIndex`): a container holding
  two entries of one name is refused at the load (`DuplicateEntryException`, WD REQ-206, CR-024),
  unless `LoadOptions.repair` is `'word'` or `'all'` (CR-031, WD REQ-207), which reads the first of each, as Word does
  after its repair, with `package.duplicate_entry` on `pkg.warnings` and in the text model's. The same
  switch decides more than one officeDocument relationship (CR-024 section 9): refused
  (`MultipleMainPartsException`), or under `'word'` the **last** relationship's target read, as a fresh
  Word reads it, the others dropped at the load so every route finds one main part and a save writes one,
  with `package.multiple_main_parts` (`pkg.multipleMainParts`). An `External` officeDocument relationship
  beside an internal one is refused at `'refuse'` and `'word'` (`ExternalMainPartException`, REQ-206's NOTE),
  checked first; under `'all'`, this package's own repair, every such relationship goes at the load, the URL
  never fetched, with `package.external_main_part` (`pkg.externalMainPart`). One with no internal one beside it
  is refused at every value, as no main part (REQ-321). `pkg.repaired` (and the text model's `repaired`
  metadata) says `own`, `word` or `none` from what the load recorded. `repair` never touches `checkLossOnSave` (D6).
- **`XmlPart<T>.getContents()` is async** because the facade builds its Jsonix context lazily;
  afterwards `contents` is synchronous. `OpcPackage.unmarshalAll()` does them all.
- **Load follows relationships** from `/_rels/.rels`; unreachable parts are not loaded. The
  registry maps content type (relationship type first, for altChunk/embedded/OLE/custom XML)
  to a part class; unknown XML becomes `DefaultXmlPart`, anything else `BinaryPart`. Custom XML
  parts are indexed by the `ds:itemID` of their properties part (read from the DOM, so that
  part stays untouched).
- **`mc:AlternateContent` is kept on load** with every branch, as docx4j keeps it, since CR-010
  phase 4 (`mcePreprocess` defaults to false). Readers take `selectedBranchOf`'s branch (the objects package's
  `mcBranchOf`: the first `mc:Choice` whose `Requires` prefixes all resolve, by URI, to `UNDERSTOOD_NAMESPACES`, the 114
  Word 365 was measured to understand, WD REQ-306; else `mc:Fallback`; else nothing, REQ-305, CR-029), mutators every
  branch, a run's element is one object segment, and a save writes every branch. The default pass (`mceKeep`) changes nothing and reports
  `mce.branches_differ` on `XmlPart.warnings` where the branches' text differs, and `mce.nothing_selected`
  where an element in a word-processing part selects nothing, and `mce.undeclared_prefix` once a part where an `mc:Ignorable` lists a prefix no
  declaration in scope binds, read as naming nothing (WD REQ-323, CR-030; a list in a branch read where it stood before a resolving load moves it) (`OpcPackage.warnings` gathers them; the text model
  raises its own at the element's address, and carries a record with no address for what its walk can't meet, an
  element a resolving load took out or one at a root). `mcePreprocess: true` resolves on the DOM before unmarshalling
  instead, as Word does on open, by the same set: it removes an element that selects nothing, a `w:tc` left with no block
  getting the paragraph Word's repair gives one, single-spaced with no space after (CR-029 D9), which Word opens silently, but keeps the element under `KEPT_HOSTS` (`c:chartSpace`, the
  SpreadsheetML workbook) and in a part that isn't word-processing (CR-029 D3), and leaves any `mc:AlternateContent` that is a part's root whole (CR-028 D10). Since objects 0.4.0 a kept branch's `w:drawing` and
  `w:pict` are typed (objects CR-009, CR-010 phase 2); the `xdr:` and `p:` drawing content, a
  worksheet's `x:controls` and `c:style` inside one stay DOM, so `worksheet.controls` is typed only
  when resolved. A code path that walks the tree itself has to choose: `selectedBranchOf` to read,
  every branch to write. At block, row and cell level the walks take a `BranchMode` (CR-013 phase 2):
  `childrenOf(v, 'read')`, `rowsOf(tbl, 'read')`, `cellsOf(tr, 'read')` for readers, `'every'` for mutators
  (`branchListsOf`; `cellLayoutsOf` gives a row's cells along each reading, for the grid); no mode steps over
  the element. A view in a branch (`inBranch`) refuses its writes (`assertOutsideBranch`, D4); a bulk edit
  writes there inside `writingEveryBranch`, and counts what a reader sees (`inUnreadBranch`). The tracked-change
  listing pairs each other branch's changes with the selected branch's as twins, resolved with them (`Listing`,
  `pairTwins`; resolve-all lists every branch's on their own, CR-013 phase 3). Kept, a Word text box's VML Fallback is unmarshalled, so jsonix decodes its
  `o:gfxdata`, which needs `@docx4j/jsonix` 3.4.2 under strict mode; objects 0.4.1's range brings
  it (CR-010 section 14.4). The floor is objects 0.11.1, over `@docx4j/jsonix` 3.13.0, whose marshal declares the
  prefixes a kept `mc:Choice`'s `Requires` names (0.4.2, CR-010 section 14.8), from the source where
  only the source bound them (its CR-011, section 14.9), on the `mc:Choice` itself, as Word does (0.5.0, its CR-012);
  which reads and writes run properties as Word 365 does (0.5.0, its CR-013; CR-015); and which reads a highlight in
  Word's palette (0.6.0, its CR-014) and an integer attribute's decimal as Word does, `value.truncated` or
  `value.refused` on a part's `ValueKeptWarning`s (0.6.0, its CR-015; CR-017 P1), and reports a value past what Word stores
  (its CR-016, `onOutOfRange`, each report naming its table entry since 0.7.0; CR-017 P2 and P3); and which reports a child its
  container never admits on read and on save (0.7.0, its CR-017, `onMisplaced`; CR-016 here), types a kept branch's `w:sdt` at its
  host's level (0.7.0, its CR-018), and keeps `w:legacy` out of its integer table (0.7.0, its CR-016 addendum: 49 entries).
  Since 0.8.0 it selects a branch by namespace over Word's set (its CR-021; CR-029 here), keeps `w:stylePaneFormatFilter`'s attributes on a save (its CR-019),
  refuses on a marshal a character XML 1.0 excludes (its CR-020), and walks a container built by hand without its `TYPE_NAME`; and `@docx4j/jsonix` 3.12.0 skips
  and reports an unknown element where it used to fail the part (its CR-015; CR-026 here). Since 0.9.0 it reads a child
  given more than once as Word does (its CR-022 over jsonix 3.13.0's `onOverwrittenElement`; CR-028 phase 2 here).
  Since 0.9.1 a marshal finds a report's path only when it reports, in time linear in the part (its CR-024, the editor's
  ED-015: every save passes `onMisplaced`, which made each save quadratic in the body's length); nothing it writes or reports changes.
  Since 0.10.0 it reads a universal measure (`10mm`) in a twips, half-point or width attribute and a width's percentage as
  Word's integer, `value.universal` and `value.percentage` on `ValueKeptWarning` (its CR-025; CR-035 here), types a cell's
  `w:start` and `w:end`, an `mc:AlternateContent` in run properties (which CR-034's pass still replaces on every read, so the
  catalogue excludes it) and Word's nested math revisions (`modules/` from docx4j `c8c09a13d`; CR-041 here), and merges a
  paragraph mark's repeated `w:rFonts` as Word does (its CR-026).
  Since 0.11.0 it binds docx4j CR-088's ISO attributes (its CR-027): a protection element's password, `w:cnfStyle`'s twelve
  (CR-007 section 9.1), a `w:numFmt`'s `w:format` and an `mc:AlternateContent` in a `w:lvl` (CR-025 section 13).
  Since 0.11.1 it reads a malformed `w:date`, `dateUtc` or `w:fullDate` as Word does, `value.kept.invalid`, where one failed the part (its CR-028; CR-018 section 7).
  WD REQ-306's two sets are on `./opc`: `UNDERSTOOD_NAMESPACES` is the objects package's, docx4j's published 114, and decides
  every markup compatibility question; `TRAVERSAL_NAMESPACES`, docx4j's 118, is what a reader here can traverse and decides
  nothing about selection. Its first 107 are a hand-kept copy of the generated modules' namespaces, plus the slicer namespaces
  nothing binds (CR-004 section 6) and the chartex `cx1` and `cx2` (this package's CR-009, section 8). Taking a Choice
  (`mcePreprocess: true`) **converts DOM into typed content**, so it can expose a binding gap the unresolved form hid: content
  the model binds only partly loses the unbound part on a re-marshal, where leaving the Choice alone would have kept
  all of it (measured, CR-004 section 7). The set follows what Word understands, so such a gap goes to the objects package (CR-029 D6).
- **Namespace prefixes** are the facade's job (objects CR-001: `NAMESPACE_PREFIXES` default,
  `mc:Ignorable` declarations kept, a kept `mc:Choice`'s `Requires` prefixes declared since 0.4.2,
  and since 0.4.3 a prefix only the source bound declared from the source,
  `xml` never declared). Nothing here touches prefixes.
- **The content API is views, not a model.** `Body`/`Paragraph`/`Range` hold a reference to
  the element and the array containing it; nothing is cached but the `Body` per container
  (a WeakMap in `parts/wml`). Text edits work on the paragraph's text segments (`segmentsOf`)
  and edit `w:t` values in place, split runs only when formatting a span, and link `PARENT`
  on everything inserted (`linkParents`). `Paragraph.text` is those segments' text, Office JS's
  (CR-012 phase 4): check 48's characters (`officeItemText`: a note reference U+0002, a break
  U+000B, a symbol `(`, an equation as Word draws it, `mathText.mts`), hidden runs left out
  (`hiddenRunsOf`, zero-width segments listed with the objects; in a cell whose table style states `w:vanish`, the table
  style a level beneath the paragraph style, `PropertyResolver.vanishedInCell`, CR-012 section 32.2, Word check 82), and so a control's placeholder (`inShowingPlaceholder`, CR-012
  section 18), a mark tracked as deleted written as nothing (`storyLayout`, `markText`, CR-012 section 19), a kept `mc:AlternateContent`'s
  selected branch read and edited in place (`alternate` on a segment; a run split inside a run-level
  branch writes the editor's ED-009 P2 pieces), so text, offsets, `Range`, `search` (`officeMatches`,
  Word's Find codes) and every edit share one reader. A tracked change's `text` reads
  `characters: 'textOf'`, the old reader, which the revisions goldens hold to docx4j's. A paragraph in
  a text box (`textbox:` addresses, `textBoxes.mts`) is read-only: mutators call `assertWritable()`. A `Range` runs
  from `start` in `paragraph` to `end` in `endParagraph`, the same paragraph unless it spans several (CR-014 phase 1):
  across paragraphs it reads a slice of `story.mts`'s layout (`body.text`'s form, which `Body.text` is too), lists
  the story's tracked changes that overlap it, and reads `font` `null` where runs differ (`MixedFont`). Its writes
  (phase 2, `spanEdits.mts`) are Word's from check 52: `delete` and `Replace` join the paragraphs in the last one's
  properties (`joinWithNext`, Accept All's), a range holding its last mark (a 'Whole' range, even within one paragraph)
  takes it and joins the next paragraph, tracked every mark in it but a last one is deleted with no `w:pPrChange`;
  `font` writes runs and the marks it holds, a toggle only where it doesn't read so already; `insertParagraph` splits
  the paragraph at the range's start or end; a range starting or ending inside a table is refused with Word's
  `GeneralException`, one holding a whole control or `w:altChunk` refused under tracking. Phase 3: `insertComment`
  puts its markers in the first and last paragraphs, and a plain `search` query holding `^p` matches paragraph marks
  across paragraphs, never a cell's or row's end or across a table's edge (`searchMarks`; `replaceText` with `^p`
  refuses), and so do wildcards (`?`, `*`, a class, `^13`; `searchWildcards` over `wildcardMatchesAcross`, check 59,
  CR-002 section 32 K7; `replaceText` refuses where a hit holds a mark). Check 54's answers (section 12): `insertParagraph` splits within one paragraph too; a mark the range
  holds goes (`dropMark`: joins the next paragraph, else its emptied paragraph goes, a cell's last kept); delete
  crosses a control's edge one level down without joining; a font property goes only where it doesn't read so already;
  a comment goes with its reference (every deletion: `Paragraph.splice` and `deleteText` take a reference run in the
  span, and the resolution removes a comment left without one, docx4j's `Removals` rule; section 12.6); `style` and
  `insertOoxml` work across paragraphs; `insertContentControl` wraps
  paragraphs held whole, else `GeneralException`; a tracked delete holding a whole control writes Word's
  `w:customXmlDelRange*` markers (`markHolderDeleted`), which the `holder` tracked change lists and resolves beside the
  Ins form (`holderChangeAt`). `hyperlink` across paragraphs still refuses. `expandTo`, `Body.getRange`, `Table.getRange`, a block
  control's and a group change's range and `Comment.getRange()` (one `Range`; `getRanges()` the per-paragraph array)
  make one. Code that takes a `Range` checks `spansParagraphs`. **The writers write Office JS's characters back** (CR-002
  section 60, `officeText.mts`): `splice` (every `insertText`, `replaceText`) inserts its text, then writes the span's
  characters that are elements as them (`writeElements`: U+000B a `w:br`, U+000C and U+000E page and column breaks, `\r` a
  `w:cr`, U+001E and U+001F the hyphens, `\t` a `w:tab`); a `\n` or `\r` is a paragraph break (E1, `breakParagraphAt`, the
  returned `Range` across them), refused before anything changes in an equation, a kept branch or a run-level control
  (F4), and inside a field's result splitting it, a `w:fldSimple` made a complex field first, as Word does (section 62.3,
  `unfoldSimpleFieldsAround`); `insertParagraph` and `Paragraph.text =` keep one paragraph (E2: `\n` a `w:br`, `\r` a `w:cr`); a
  plain-text control takes a break as its kind does (F3); the characters XML 1.0 excludes are dropped (E3), and
  `XmlPart.getBytes` refuses a part still holding one (D3). **A write at a paragraph's End** (`insertText('End')`, its End range at any location, its Content range's End and After, so a body's or a cell's End) goes through `Paragraph.writeAtEnd`, after everything the paragraph holds and into none of it (a run-level control, a link, a revision, a field, markers, a text box), in the last item's run properties only where that item is a run holding text, the End range's After in none (CR-002 sections 63.24 to 63.27, checks 69 and 70); a range that merely ends there writes as `splice` does. A block-level control bound by `w:dataBinding` (untyped,
  `w:text`, `w:richText`; not a flat OPC node) holds one paragraph: every write that would give it another block is
  refused (CR-002 section 61, `assertControlHolds`), it reads as `PlainText`, and `getContentControls({ types })` finds a
  kind as Word's does. `Font` and `Paragraph` reads report **effective**
  formatting through the `PropertyResolver` (and, for `Font.name`, the `RunFontSelector`); `Font` reads every run in scope
  (a paragraph's: the runs of its text), `null`, `''` or `Mixed` where they differ, a paragraph with no text its mark, an
  automatic colour `#000000`, as Office JS (CR-002 section 59), a theme colour the colour Word draws (CR-008 phase 2; the
  direct view keeps `w:val`);
  `{ direct: true }` on `getFont` / `formatting` reads the direct values, and writes are always
  direct. In a table cell the effective reads pass the paragraph's `cellContext`, so they include
  the table style and its conditional formats (CR-007). `test/office-js-subset.ts` must stay assignable: it is the Office JS promise.
  Fragments (`wml`), the element builders (`p`, `r`, `t`, `tbl`, `tr`, `tc`, `sdt`, `sdtPr`,
  `inlinePicture`), the run mapping (`applyRunOptions` / `readRunOptions`, `rPrToElements` /
  `rPrFromElements`), the `w:sdt` accessors (`sdtProperty`, `sdtKindOf`, `nextSdtId`) and
  traversal (`walk`, `walkAll`, `find`, `linkParents`, `textOf`) are imported from
  `@docx4j/generated-objects-ts/builders/wml`, and `deepCopyAs` / `deepCopyAsSync` from the
  facade (objects CR-003 phase A, in 0.1.4); do not re-create them here. Run holders (`w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`) keep their runs under
  `customXmlOrSmartTagOrSdt`, not `content`: always go through `runItemsOf`.
  objects CR-002 specifies and move there when it lands.
- **No runtime import cycles:** `Part` gets its relationships-part factory through
  `setRelationshipsPartFactory`, and `OpcPackage.load` picks subclasses through
  `packages/registry.mts`; each package module registers itself, `packages/index.mts` imports all.

## Tests

`test/*.test.mjs` on Node's runner, against `dist/` (`content.test.mjs` covers the content API,
`create.test.mjs` the created docx, pptx and xlsx, `directory.test.mjs` the `./node` container and
`clone()`, `omml.test.mjs` an equation in DrawingML text (docx4j `OmmlInDrawingMLTextTest`),
`sml-extensions.test.mjs` the Excel 2010/2013 extension parts (CR-004),
`kept-branches.test.mjs` the content API over kept `mc:AlternateContent`, resolved and kept loads compared (CR-010 phase 3),
`text-extraction.test.mjs` the text extraction suite and agreement test (CR-012 phase 0: `test/text-extraction/`, docx4j's
suite copied unedited by `scripts/copy-text-extraction-suite.mjs` at the commit its `manifest.json` names, never edited here,
the 17.3.7 release since CR-036 phase 0 and docx4j `4a59d6fe9` since CR-036 section 5.6 (`INSPECTION.md` and the oracle; `9296d18b0` from section 5.4), `broken-part/` and `compact/` run as they stand, three of `broken-part/`'s labels claimed since CR-012 section 31 and three since section 36, `WD 0.72 (3)` left, the agreement test's eight files whose styles or numbering part can't be read compared since then, resolve-all reading them; the engine since phase 2 is `test/text-extraction/adapter.mjs`, and a claimed row that fails,
or a count that moves, fails the test; `phase0/` and docx4j CR-069's `dpp/`, whose Word text saves `verifyWordSave` reads by encoding),
`content-skipped.test.mjs` CR-025's: each host and attribute's `part.skipped` held to the source, a part read and not changed copied, over every fixture with skipped content injected, the gate, `checkLossOnSave`, `clone()`, CR-021's pass and the real file,
`fragments.test.mjs` CR-005 section 11's: the editor's proposal 46 check (`test/fragments/`, Word 365's saves of 46a, 46b and 46c in compatibility modes 12 and 15, copied unedited from the editor's `c71ebd6` with a SHA-1 manifest): the `od:progid` control held to Word's resolution of docx4j's chunk paragraph for paragraph, the `w15` control to Word's fill on open, `keepSourceFormatting` to Word's `w:matchSrc`, the reconciliation (styles, lists by their labels, the section), the altChunk route to docx4j's form, `w15Mapping` and `w15FlatOpc`, placement, what is dropped, ids, a header, and what is left with a note; the text model's reading of a plain text control mapped to a Flat OPC node pinned as a known difference,
`relationships-namespace.test.mjs` CR-025 section 8's: docx4j's `rn-*` round (`test/rels-namespace/`, with a SHA-1 manifest), each form refused at the load naming its part, Word's saves read as their controls, flat OPC, and a relationships part's other dropped content on `pkg.warnings`; and under `repair: 'word'` (CR-031 section 2.3) each form read as its control, said once, saved in the right namespace with every part kept,
`rels-not-read.test.mjs` CR-032's: docx4j's broken-part files 100, 119 and 120 at the 17.3.6 release with Word's saves and texts and the family's two tables (`test/rels-not-read/`, copied unedited with a SHA-1 manifest), each file at each value of `repair` read short as docx4j reads it, the tables' tokens in the three views by the suite's `verify`, `with_option` held to Word's text, the save refused at the default and written under `word`, `all` and `checkLossOnSave` off, `_rels/.rels` without its main part refused, and the shapes (a cut in the root's start tag, a fault mid-part, a `Relationship` without a `Target`, a comment and a `>` in a value, a wrong namespace before a break),
`doctype.test.mjs` CR-033's: Word's two DTD rounds (`test/doctype/`, docx4j-python's dtd-word-check and dtd2-word-check through the portfolio's bridge, copied unedited with a SHA-1 manifest): the forbidden parts refused or read as Word repairs them, dtd-18's text and save Word's, every other case read with `xml.doctype` and Word's reading, the subset as XML 1.0 has it (an entity, a default, an external subset), the limits and nothing fetched, and the edited save without each DOCTYPE,
`repair-option.test.mjs` CR-031's: the share's `x-ext-*` files (`test/repair/`, copied unedited with a SHA-1 manifest that records Word 365's refusal of each open), each refused at `refuse` and `word` and read at `all` with `package.external_main_part`, `repaired: own` and a save holding no `External` relationship, held to D7's Word round of those saves (`ctra-*`: Word opened all eight silently, its text and its save held here); `repaired` at every value, `checkLossOnSave` left alone (D6), and the text model's `repair`,
`save-classes.test.mjs` CR-025 section 10's: each skipped item's class held to Word check 76's own verdicts (every file Word opened silently holds no lost item but `76t71`, every one it refused that holds an item holds a lost one, the refusals listed held to the bridge's results), each row of section 10.3's table in memory, a part holding both classes, the copy, sections 11's and 12's ISO password on a protection element and custom number format, and section 16's, ONLYOFFICE's `pic:nvPr`, held to Word's round core-ts-nvpr (`test/picture-nvpr/`, with a SHA-1 manifest),
`unknown-elements.test.mjs` CR-026's: every check 76 source Word saved held to Word's text, section 3.7's pass by shape (D7 to D11), the hosts by parent, a fragment refused (D12), and `76t71`, which Word reads differently, pinned as a known difference,
`nothing-selected.test.mjs` CR-029's: Word's rounds (`test/nothing-selected/`, copied unedited with a SHA-1 manifest, outside `fixtures/`): the 142 files read as Word's text by both load routes and `mce.nothing_selected` exactly where Word shows neither branch, `rw-24` at a root, the `tc-empty` round, each level's warning and its `detail`, the pass's removal and where it keeps the element, the default load keeping it, and `wpi`'s resolved round trip,
`main-part-root.test.mjs` CR-028 D10 and D11's: Word's 40 files of a main part's root (`test/main-part-root/`, docx4j's at `4b26e7422` and the bridge's `rq-*`, each named, with a SHA-1 manifest) held to a table of which root reads as what, the roots read held to Word's text by both load routes, those refused refused, the rest empty with `part.unexpected_root`, their writes refused and their saves copied, and the shapes no file holds,
`mc-rpr.test.mjs` CR-034's: Word's rounds in `test/mc-rpr/` (docx4j CR-091's symex1 to symex4, the portfolio's mcvanish1, docx4j's reparts-w1, each copied unedited with a SHA-1 manifest; check 86's probes built by `build.mjs`, Word's saves in `check86/`): 26 sources by both load routes held to Word's save read the same way, fact for fact (every run's properties by character, marks, tracked originals, the probed styles, defaults and levels), Word's normalising and the objects package's plain repeats (reparts-w1's T1 and T3; T6 merged as Word's since objects 0.10.0) pinned; mcvanish1 through the readers (docx4j's `wordsMcvanishRound`), Word's emoji file saved after an edit, the untouched and edited saves, `isUnchangedSinceRead`, `insertOoxml`, nothing selected, a nested element's `Requires` decided where it was written (the resolving load's too), docx4j phase 3's repeats, and the containers no round has,
`emoji.test.mjs` CR-040's: the character's rules; symex1's sources and Word's saves through the text model by both load routes, held to Word's text, with the load pass's warnings; `Paragraph.text` and `Body.text` reading each `w16se:symEx` as `12`, and `officeOffset` set only where the character is as long; D7's search rule by every kind of query; section 6.2's ranges (an edge inside an emoji widened, an insertion point inside one refused); docx4j's `TrackedChangesEmojiTest` mirrored; and the Office JS rounds `core-ts-emoji` and `core-ts-emoji-search` (`test/emoji/`, `build.mjs` and `build-search.mjs` writing every input and script, Word's reports and saves in `results/` and `results-search/` with SHA-1 manifests), each job's own script run through the Word shim and held to Word's report and save, every difference pinned (the bridge's markup view, Office JS's failing listing, D1, Word's normalising, `Font.name` on `createPackage()`'s runs),
`undeclared-ignorable.test.mjs` CR-030's: the portfolio's `ui-*` round (`test/undeclared-ignorable/`, with a SHA-1 manifest), `mce.undeclared_prefix` per part by both load routes and in the text model, Word's text, `part.skipped`'s `ignorable`, and the saves to REQ-323's outcome,
`missing-parts.test.mjs` CR-037 phase 1's: check 83's and 84's probes (`test/missing-parts/build.mjs`) and docx4j-76's `dx17-mp-w1` (`test/missing-parts/`, each round with a SHA-1 manifest), every binary shape read as absent at every value of `repair` and every XML shape refused, docx4j's `MissingPartSaveTest` mirrored (its XML cases as D2's departure), the save, `clone()`, flat OPC and a directory, each reader, the inspector held to docx4j 17.3.10's findings, and Word's saves read as Word's text,
`math-revisions.test.mjs` CR-041's: docx4j's `MathNestedRevisionTest` and `MathStructureNestedRevisionTest` mirrored (their LaTeX halves since CR-012 section 36; no MathML converter here), and the rounds mathrev-w1 and mathrev-w2 (`test/math-revisions/`: each input, Word's save and PDF; docx4j 17.3.10's listing, Accept All and Reject All of each, made by `docx4j/MathRevProbes.java`; SHA-1 manifests), every file by both load routes with nothing skipped, its listing docx4j's but for a run-level revision's text around math (pinned), its resolutions docx4j's, and each input read as Word's save of it,
`para-ids.test.mjs` CR-002 section 66's: every route that adds a paragraph or a row, on Word's own save, leaving each with a `w14:paraId`, as Word needs to keep a file's ids (check 79),
`numid-zero-indent.test.mjs` CR-027's: docx4j's `NumIdZeroIndentTest` mirrored, `w:numId 0` through `getEffectivePPr` and `Paragraph`, no golden having the shape,
`inserted-field-view.test.mjs` CR-012 section 36.11's: docx4j's `InsertedFieldViewTest` mirrored, each view held to its resolved copy in four readings,
`list-start.test.mjs` CR-001 section 30's: where a list level starts, held line for line to Word's text of docx4j-python's round cr033-l (`test/list-start/`, with a SHA-1 manifest) and to docx4j's `LevelWithoutStartTest`, and the levels the list methods add,
and its section 31's, counts of 0, 1 and 2 in every number format and `w:isLgl`, held to Word's text of two files of the portfolio's round wd116,
and its section 33's `w:isLgl`, on docx4j's round cr043-tw1,
`number-formats.test.mjs` its sections 32 and 33's: Word's rounds core-ts-number-formats and core-ts-numfmt-2 (`test/number-formats/`, thirteen documents with Word's text, a SHA-1 manifest), 27,639 labels in 60 formats through the text model,
`language.test.mjs` CR-042's: Word's round core-ts-language (`test/language/`, with a SHA-1 manifest): date controls and fields in 15 languages, the fonts of theme text, English number words in lists and fields, case switches and `w:caps` in seven languages; `pkg.defaultLanguage` through every reader and writer; a style added to a document with no styles part leaving the rest as it was; `createPackage`'s languages by the portfolio's table (`test/created-parts.mjs` gives the older rounds' builders its parts as they were),
`word-names.test.mjs` CR-042 sections 13 and 14's: Word's rounds core-ts-names, core-ts-names-2 and core-ts-names-3 (`test/language/names/`, with a SHA-1 manifest): every month and day in 118 languages and 531 more tags, every letter that has another case, when French has `1er`, a date's commas, months with and without their day, capitals of accented letters, 839 numbers in a format, the order of switches, `\* Caps` beside an apostrophe, all Word's but for section 13.6's departures, each held to Word's answer and to ours; and the names table held to the files it is made from,
`japanese-dates.test.mjs` CR-042 sections 14.6 and 14.7's: Word's rounds core-ts-japanese-2 (788 cases: a property's day and time, afternoons, other letters and languages, sums in a text, each difference from Word listed by cause) and core-ts-japanese (`test/language/japanese/`, with a SHA-1 manifest): 251 `DOCPROPERTY` fields and 259 date controls in Japanese pictures, as Word has them but for dates before 1900 and text in Japanese of no region, filled as they are read; the eras' edges, and a property's date by its picture,
`partly-deleted-field.test.mjs` CR-002 section 79.1's: 43 files of four Word rounds (`test/partly-deleted-fields/`, with a SHA-1 manifest), Accept All and Reject All of each held to Word's saves paragraph for paragraph and each view to its resolved copy, the eight whose field ends in another container pinned, eleven through the Word shim, docx4j's `PartlyDeletedFieldTest` mirrored,
`last-paragraph.test.mjs` its section 79.2's: Word's round core-ts-last-mark (`test/last-paragraph/`, with a SHA-1 manifest), 32 resolutions Word's, docx4j's `RejectedLastParagraphTest` mirrored; `documentShape` in `helpers.mjs` is what both compare,
`custom-num-fmt.test.mjs` CR-001 section 29's: docx4j's `CustomNumberFormatTest` mirrored on its three documents (`test/custom-num-fmt/`, copied unedited with a SHA-1 manifest), the labels Word 365's, and `List.setLevelNumbering` and `setLevelBullet` replacing Word's custom `mc:AlternateContent`,
`part-not-read.test.mjs` CR-012 section 31's: docx4j's `PartNotReadTest` mirrored on the suite's `part-not-read/` (its six numbering rows pinned where this package writes Word's default list and docx4j's expected texts have none, its emulator test where the content API refuses the package, its embedded one pending), and resolve-all on a package whose styles or numbering part can't be read (the listing and the content API still refusing, the part saved as it was, Reject's list-indent rule reading the numbering part where only the styles part is broken),
`inspect.test.mjs` CR-036's: the suite's inspection table's rows of every kind through the adapter's `inspect` hook (advertised since phase 3), 227 by occurrence and field, the addresses D7 names pending, every fixture's status, skipped and undecided entries; read-only, nothing fetched, the editor's view (D2), the `Extractor`'s record changing no output over every document the text goldens read (D7), a resolving load (D10), and docx4j's `InspectTest` where a phase reaches,
`inspect-by-view.test.mjs` CR-036 section 5.7's: each finding's group and `isIn` by the view's own formatting, held to the text the text model writes (docx4j's `OriginalFormattingTest`'s inspector cases mirrored), one known corner pinned,
`inspect-ranges.test.mjs` CR-036 phase 2's: docx4j's `InspectRangesTest`, and the inspector's table held to the objects package's on every probe of `test/integer-attributes/`, its one difference (a `-1` Word's save writes for 65535) pinned,
`inspect-faces.test.mjs` CR-036 phase 3's: `InspectFace` held to docx4j's readings of the suite's 21 faces field by field, the fixture's font findings to docx4j's summaries, `named()` to docx4j's on 50 names (`test/inspect-faces/`, `test/java`'s `FaceHarness`), docx4j's `aHostileCmapCostsOneFacesBudget`, `aFaceHoldsItsMapCompactly` and `manyWideFacesReachTheTotal` (its inspection half), the de-obfuscation and the refusals, and docx4j CR-050 phase 7's four `InspectTest` cases (the Persian fold, the slot, U+F020, an Arabic letter's width; section 5.6; `fonts.test.mjs` holds `RunFontSelector.isEastAsiaSlot` to `fontFor` on every BMP character),
`metafiles.test.mjs` CR-036 phase 3's: the metafile reader held to docx4j's answers on its 80 metafiles (`test/metafiles/`, the 21 with text or refused copied with a SHA-1 manifest, `MetafileHarness`) and on 74 built cases (`test/metafiles/build.mjs`: the object table, SYMBOL, glyph indices, the line rule, the framing, and each character set's code page), D13's two differences asserted,
`code-pages.test.mjs` CR-036 D11's: each code page's characters and malformed shapes as JDK 21 decodes them, UTF-16LE's as Java's,
`inspect-resolver.test.mjs` CR-036 section 5.4's: docx4j's `InspectResolverTest` (the toggles across style levels, a table style's conditional formats, theme colours),
`table-context-text.test.mjs` CR-012 section 32's: docx4j's `TableContextTextTest`, the text model reading a cell in its table context,
`check82.test.mjs` CR-012 section 32.1's: Word check 82, the bridge round core-ts-table-vanish (`test/check82/`: the template `build.mjs` writes, the script, Word's results with a SHA-1 manifest): Office JS's `Paragraph.text` and Word's PDF follow the table style's `w:vanish` as the text model does, and so does this package's since section 32.2 (`hiddenRunsOf` and `PropertyResolver.vanishedInCell`), the check's script run through the Word shim; `Table.values`' end of a nested table (`\r\n` here, Word's `\t\t`) pinned,
`toggle-w1.test.mjs` docx4j's `ToggleWordTest` on the portfolio's Word round toggle-w1 (`test/toggle-w1/`, copied unedited from docx4j `9296d18b0` with a SHA-1 manifest): the text model's hidden runs, the inspector's `text.hidden` and the resolver's strike, double strike and bold, each Word's on all 24 cases,
`labels-and-struck.test.mjs` CR-012 section 33's: docx4j's `ListLabelsAndStruckTest` on its own document (`test/labels-and-struck/`, copied unedited with a SHA-1 manifest) and `OriginalFormattingTest` mirrored, each kind of bullet with `w:lvlOverride`, the pairs of `~~` in plain text and Markdown, the original view's style, list, indent and run properties held to Reject All's, a reading changing nothing (the agreement test in `text-extraction.test.mjs` compares Markdown and blocks too since then, table C23 of `cr043-tracked.docx` its one difference),
`deleted-list-labels.test.mjs` CR-012 section 34's: every paragraph's `listItem` held to Office JS's on the round `core-ts-delcount-labels`' four documents (`test/deleted-list-labels/`: its script run through the Word shim, Word's reports in `results/`), `Body.listLabels()` to Word's `ListString` for the 79 list paragraphs of docx4j's clause-numbers probe (`test/clause-numbers/`), both with SHA-1 manifests, and the shapes neither has,
`bound-reading.test.mjs` CR-012 section 27's: the text model's reading of linked controls (`test/bound-reading/`, with a SHA-1 manifest): thirteen probes held to Word 365's saves, 43 files at `repair: 'word'` to Word's repairs, docx4j's `LinkedPlaceTest` table in three modes, `BoundControlTextTest` and `XPathEnhancerTest` mirrored, the text before a fill held to the text after it (the policy's rule 6), `sdt.stored_surface` with it, a repeat of 60,000 nodes bounded and a table of 1,000 rows read and filled in time,
`fields.test.mjs` CR-012 section 36.4's (`test/fields/`, with a SHA-1 manifest): the evaluators held to docx4j's answers for 3,000 field codes in two sets of number symbols, the text model to its fields and text on the 99 committed documents holding a field it computes (three with a date in the run's language pinned, REQ-524), both to Word 365's results of docx4j's probes, each difference listed; docx4j's `FieldValuesInfoTest`, `FieldValuesPromptsTest`, `FieldsNeverStoredAndTriggersTest`, `FieldPartAndSimpleSetTest`, `AbsentPropertyFieldsTest`, `NumberSymbolsWordTest` and probe tests mirrored; the departures of section 36.7; and section 36.9's, a field with no end: the 16 files of Word's round core-ts-field-no-end (`no-end/`) held to Word's text save and Word's own save, fifteen shapes in six readings and by block, `field.no_end` at every `repair`, and the inspector's findings in its code, inspected as text; and section 36.10's, docx4j's 40 shapes of an end in a simple field and 20 more; the `\*` switches, in order, held to all 483 fields of Word's rounds core-ts-numfmt-2 and docx4j's caps-w1 (`case-switches/`); and CR-012 section 39's two warnings, docx4j's `FieldWarningsTest` mirrored; and docx4j's round hash-w1 (`hash-w1/`), a `\#` picture on 37 texts, 599 fields,
`text-chunks.test.mjs` CR-012 sections 36.2 and 36.3's: SmartArt and chunks over documents built there, each read by docx4j too,
`omml-to-latex.test.mjs` CR-012 section 36.1's: docx4j's LaTeX for 250 equations (`test/latex/`), docx4j's `OmmlToLatexWrappersTest`,
`tracked-numbers.test.mjs` CR-012 section 35's: the `markup` view's numbers held to Word's printed pages (`test/deleted-list-labels/printed/`, 83 of 86, the other three Word's `w:startOverride` quirk, not followed) and screen (`on-screen.docx`), docx4j's `TrackedNumberTest` mirrored,
`text-options-comments.test.mjs` CR-012 section 29's: one setting for comments (WD 0.91, python's CR-035), held as options and as text, the old `include: comments` spelling and the refusal of a call contradicting itself,
`text-caps.test.mjs` CR-012 section 24's: docx4j's `CaseMappingTest`, `DropCapJoinTest` and `TextOptionsProfileTest` mirrored, the
generated table's version and source, `w:dstrike`, and a Word save under `profile: word-text`,
`text-model.test.mjs` the text model itself (docx4j's `TextsTest`, `TextsTocTest` and `TextsPhase2Test` where phase 2 reaches, and
this package's own: a byte-for-byte save after a reading, `officeOffset`, the part overloads under one `TextContext`;
a `SET`'s result never shown, on docx4j's field probe and Word's save of it in `test/fixtures/fields/`, CR-012 section 26; a part that cannot be read, on section 28.1's probe built in memory and CR-020's store probe, CR-012 section 28),
`markdown.test.mjs` the Markdown (docx4j-markdown's `MarkdownTextModelTest`, `MarkdownExportTest`, `MarkdownExportExtensionsTest`,
`MarkdownAlternateContentTest`, `MarkdownHostileLinksTest`, `MarkdownHostileMarkupTest` and `MarkdownVerticalAlignTest`, with docx4j's
strings, docx4j-core's `LinkTargetsTest`, and `blocks()`),
`mc-fun.test.mjs` CR-013's: docx4j's `mc-fun` probes (`test/mc-fun/`, copied with a manifest, outside `fixtures/`) read by
every reader against Word 365's saves, docx4j's `TrackedChangesAlternateContentTest` (twins, resolve-all, rows, cells, records), D4's
refusals, and the mutators reaching every branch,
`readers.test.mjs` CR-012 phase 4's: `Paragraph.text`, `Body.text`, whole ranges and `search` against Word 365's JSON on check
48's, 48b's and 51's files (`check48Bytes`, `check51Bytes` build them in memory; never commit the `.docx`), cells, controls,
comments and notes of several paragraphs, equations, hidden text, the `textbox:`
addresses agreeing with the text model over every fixture holding a text box, the read-only boxes, the notes' and comments'
addresses, and `outline()`; and check 58's file and snippet (`test/fixtures/check58/`, `check58Bytes`) held to each other and
run through the shim in both modes and held to Word's runs (K1 to K6), and check 59's (`test/fixtures/check59/`, where a
wildcard matches a mark) through the shim until Word's run is back,
`ranges.test.mjs` CR-014's (and docx4j CR-043 section 17's text-left probe with Word's saves in `test/s17/`, with a SHA-1
manifest, Accept All and Reject All held to Word's): check 52's file (`check52Bytes`, `test/fixtures/check52/`) and its Script Lab snippet held to each
other, every case parsed by the snippet's own parser and every word it searches for in the file once, Word 365's run and its
report after Accept All of the same cases, and `acceptAllRevisions()` on Word's save after the run held to Word's own Accept All,
region for region (`test/check52/`, Word's saves, outside `fixtures/` like `mc-fun/`, with a SHA-1 manifest; phase 0; cases 86
to 95 are CR-002 section 55's); and phase 1's reads, held to Word's by running the check's own snippet (`CHECK52.runCheck`)
through the Word shim on the same file and on Word's saves, and check 53's (`test/fixtures/check53/`, phase 1's unmeasured
choices, read only, Word's runs in Simple and All Markup) the same way, every difference left listed; and phase 2's writes,
the snippet's `run` mode through the shim held to Word's run, to each region's markup in Word's save after the run, and,
accepted, to Word's Accept All; and check 54's (`test/fixtures/check54/`, phase 2's unmeasured choices and phase 3's
controls; Word's Accept All save in `test/check54/`) the same way, its run and, accepted, its Accept All,
`characters.test.mjs` CR-002 section 60's: check 55's and 55b's files (`check55Bytes`, `check55bBytes`, `test/fixtures/check55/`) and their Script Lab snippets
held to each other, every case parsed by the snippet's own parser, and the snippet run through the Word shim; Word 365's
run (its JSONs beside the build, its save in `test/check55/`, outside `fixtures/`, with a SHA-1 manifest), the shim's run of
both held to Word's case for case, the decided differences listed, and each section 60 rule,
`bound-controls.test.mjs` CR-002 section 61's: check 56's snippet file and snippet held to each other and the snippet run through the Word
shim, and its four files to open holding their shapes (`check56Bytes`, `check56OpenFiles`, `test/fixtures/check56/`); Word 365's
run (its JSON beside the build, its saves and repairs in `test/check56/`, with a SHA-1 manifest), the shim's run held to
Word's, and each section 61 rule,
`bound-cells.test.mjs` CR-002 section 73's, 74's, 75's and 77's (section 77's: docx4j-python's round cr049-e's four files with a marker in the text a fill replaces, `marks/`, held to Word's saves; rich text bound by `w15:dataBinding` to text through the same table of edits, a control at each edge of a bound one and in it, `setMapping` round another, and 25 check box values): docx4j-python's Word rounds cr049-w0, -w1 and -w2 (`test/bound-cells/`, copied unedited with their `SHA1SUMS`, `word.tsv` what Word did with each): every file filled and held
to Word's text or left with a note, filled and written back twice with no node changed, each shape left as it is in six kinds, a position condition, 30 edits in a bound cell, a table of one cell and a block control, tracked and not, each reaching the node or refused with nothing changed, columns, mappings, `delete`, the text boxes the binding doesn't reach pinned, and this package's own round core-ts-bound-kinds (`kinds/`, `build-kinds.mjs`: a list, a combo box, a date, a check box and `w15:dataBinding` to plain text, round two paragraphs or a cell of two, each filled to the one paragraph Word keeps) (XHTML round a cell or a row is in `html-binding.test.mjs`); and section 74's, a value that stopped the whole fill: a position condition over a browser's `document.evaluate` (the `xpath` package's own, which throws as a browser's does), an XPath that can't be evaluated over three engines, and in `html-binding.test.mjs` an empty XHTML value,
`fields-equations.test.mjs` CR-002 section 62's: check 57's file (`check57Bytes`, `test/fixtures/check57/`) and its Script Lab snippet held
to each other; Word 365's run (its JSON beside the build, its saves in `test/check57/`, with a SHA-1 manifest), the shim's run held to
Word's case for case, this package's save after the run and Word's, each accepted and rejected here, held to Word's saves region for
region, the readers on Word's saves, and section 62.3's rules (a `w:fldSimple` split, an equation deleted under tracking),
`theme-colors.test.mjs` CR-008 phase 2's: docx4j's colour vectors (`test/theme-colors/`, copied unedited with a SHA-1 manifest,
outside `fixtures/`), every probe case resolved through its host's `ThemeColors` and held to Office's reading at docx4j's bar and to
docx4j's own tallies family by family, docx4j's `ThemeColorsTest` and `ThemeColourOutputTest`'s resolver cases, and `Font.color` on the
probes against what Word drew,
`runprops-word365.test.mjs` CR-015's: docx4j's run property probes (`test/runprops-word365/`, copied unedited with a SHA-1 manifest,
outside `fixtures/`), each of the 376 markers held to Word's save of its probe through the resolver, the text model, `Font` and a round
trip; docx4j's `RunPropertiesWord365Test`, `OnOffAttributesTest` (every `Boolean` attribute of the wml mapping), `ColourNormalFormTest`
and `ColourNormalFormOptOutTest`; D8's warnings and save report; and check 60's file (`check60Bytes`, `test/fixtures/check60/`, built
from 25 of the probes) and snippet, run through the shim and held to Word 365's run (`60-runprops-word365.json`), the WordApiDesktop
properties the shim lacks held to the resolver; and check 61's (`check61Bytes`, `test/fixtures/check61/`: the sixteen highlight names
read and written) through the shim, held to Word 365's run with the objects table's 39 differences listed; and check 62's
(`check62Bytes`, `test/fixtures/check62/`: 7,225 colours written to a highlight, for Word's snapping rule) through the shim, and
Word's run (`62-highlight-snap-word365.json`) pinned where it speaks plainly (the grey and channel ramps),
`placeholders.test.mjs` CR-002 section 63's: check 63's file (`check63Bytes`, `test/fixtures/check63/`: Office JS's writes into a
control showing its placeholder) and snippet held to each other, Word 365's run (its JSONs beside the build, its saves in `test/check63/`, with a SHA-1
manifest) pinned case by case: run 1, in Design Mode, and run 2, with it off, which the shim's run is held to (section 63.17); and check 64's
(`test/fixtures/check64/`: the same writes on controls in Word's form, with a glossary Word made, and on controls Word makes) through the shim,
and Word's run (its saves in `test/check64/`) pinned the same way; and check 65's two files (`test/fixtures/check65/`: D8's form with no glossary part,
and with a glossary of one part) through the shim, and Word's runs (its saves in `test/check65/`) pinned: the reference gives Word's form, only an entry keeps it through Word's save, and a glossary without its styles loses the Placeholder Text style, and check 66's two (`test/fixtures/check66/`: D9's glossaries, the document and styles parts, and Word's six) through the shim, and Word's runs (its saves in `test/check66/`) pinned: the two alike;
and section 63.12's: a tracked Replace over a control's markup, accepted and rejected (D3), the level beside a block control (D6), bound nodes (D7),
placeholders in Word's form (D8) and the glossary written on save (D9); and check 67's three files (`test/fixtures/check67/`: check 58's writes into
the bare form in four phases, the view and the tracking mode, through two lookups, for why checks 58 and 63 disagree) and snippet held to each other and run through the shim,
and Word's run (its saves in `test/check67/`) pinned and the shim held to it: every write a plain run, as check 58's, check 58's save pinned too, and only check 63's run 1 saves holding `w:formsDesign`;
and check 68's (`test/fixtures/check68/`: the run properties a write into a placeholder takes, and an entry under a control's own) file and snippet held to each other, and Word's run (its saves in `test/check68/`) pinned and the shim held to it;
and check 69's (`test/fixtures/check69/`: a write at a paragraph's End past a placeholder control, a hidden run or a control holding text, by every route) file and snippet held to each other and run through the shim, and Word's run (its saves in `test/check69/`) pinned and the shim held to it (section 63.27);
and check 70's (`test/fixtures/check70/`: the same at the endings check 69 left, a bookmark, comment markers, a tracked deletion or insertion, a field, a text box, and D13's runs before a control) file and snippet held to each other and run through the shim, and Word's run (its saves in `test/check70/`) pinned and the shim held to it, its three non-placement differences listed (section 63.27),
`measurements.test.mjs` CR-002 section 65's: check 71's file (`check71Bytes`, `test/fixtures/check71/`: Office JS's measurement setters past
Word's 16-bit ranges) and snippet held to each other and run through the Word shim; Word 365's run (its JSON beside the build, its save in `test/check71/`,
with a SHA-1 manifest) pinned, and every case where the shim differs listed (section 65.5's D1 and D2); and each setter's limits, message and refusal before any change;
and check 71b's file (`check71bBytes`, `test/fixtures/check71b/`: the same setters at and either side of Word's own limits, below storage, for D2) and check 71's
snippet, a copy held equal; Word 365's run (its JSONs beside the build, its save in `test/check71b/`, with a SHA-1 manifest) pinned, and the shim's run held to
it case for case, its one difference listed (section 65.9),
`check72.test.mjs` CR-016 D5's: check 72's 18 files (`check72Files`, `test/fixtures/check72/`: one misplaced child each, per rule of docx4j CR-064's five sets, for
Word's repairs), and each file's fate here (a `target.misplaced` warning at the load, the readers see two, the save refused but 72m's, whose string the runtime dropped at the read, and under the opt-out fifteen written back as held; CR-016 sections 7 and 8;
the bare breaks 72e and 72j, since CR-021, `br.outside_run`, nothing misplaced, and the save Word's save's structure), and Word 365's run (its saves and screenshots in `test/check72/`, with a SHA-1 manifest): 11 files don't open (no repair offered), 7 are repaired silently, the child moved to the nearest place it fits, a string in a run dropped (section 7.1),
`misplaced-content.test.mjs` CR-016 phase 2's: section 2's five direct edits refused at save with the part, the path and docx4j's fix, nothing written; the opt-out writing as held
onto `pkg.lastSave.misplaced`; `checkContent()` on check 72's files leaving the part untouched and the untouched save unrefused; D7's warning fields per file; the gate over every
fixture and `mc-fun` file; the facade's walk reaching a container built without its `TYPE_NAME`, since objects 0.8.0,
`universal-measures.test.mjs` CR-035's: six Word rounds' parts beside Word's saves (`test/universal-measures/`, copied unedited from the objects package with a SHA-256 manifest), each probe read by both load routes and saved after an edit with Word's integers, the margins of cr089-w2 resolved to those of Word's saves, docx4j's `CellMarginsTest` mirrored, the negative sizes, the unstated page margins, and D5's gate and list,
`integer-attributes.test.mjs` CR-017's and CR-002 section 65.3's: docx4j CR-065's and CR-066's probes and Word 365's saves (`test/integer-attributes/`, copied
unedited from the share with a SHA-1 manifest, outside `fixtures/`): rounds 5 and 6's 660 integer cases, a `value.out_of_range` warning on load and on
`pkg.lastSave` exactly where Word's save changed the value, its rule or its attribute (432, the objects package's own count), `wordReads` what Word wrote,
every value written as held, Word's saves reporting nothing; round 2's 64 decimals and odd forms read as Word's saves have them (the six known
differences stated, strict both ways; the refused forms dropped and reported); `keptRange` held to the objects package's `wordIntegerReading` at every
boundary of its 49 entries; `WORD_STORAGE`'s rows the objects table's, narrowed only where a row says why; a value set by code reported on save with its
path; no fixture holding one,
`store-items.test.mjs` CR-020's: docx4j CR-058's five probes and Word 365's saves (`test/store-items/`, copied unedited with a SHA-1 manifest,
outside `fixtures/`), docx4j's `StoreItemRepairTest` and `BoundDateFormatTest` mirrored, every control after `applyBindings` held to Word's save (the
dates in Word's zone), the readers writing nothing, and check 73b's snippet through the shim held to Word's runs (checks 73 and 73b's JSONs),
`br-placement.test.mjs` CR-021's: docx4j CR-073's br-placement probe and Word 365's saves (`test/br-placement/`, copied unedited with a SHA-1 manifest,
outside `fixtures/`): each probe's `br.outside_run`, `Paragraph.text` and the text model held to Word's save (`br2-3`'s bare field code saved as one, D5, pinned), the save
after unmarshalling unrefused and each story part's tokens (docx4j `BrOutsideARunTest`'s comparison, `breakTokens` in `helpers.mjs`) Word's save's, an untouched
save byte for byte, docx4j's edge tests mirrored, `insertOoxml`'s two routes and a caller's own hook, and check 76's `76m`, `76n`, `76u`, `76w` and `76z` (`check76Files`, `test/fixtures/check76/`) held to Word's saves (`test/check76/`, with a SHA-1 manifest), the shapes Word refuses or nothing measures pinned,
`dates.test.mjs` CR-018's: the zone option and its refusals, a revision stamped and a `w:date` without `dateUtc` read in five zones (docx4j's `PackageDateTimeZoneTest`
mirrored), a comment to the minute, the bound-date opt-in off and on, `writeTimesOnSave` on a created, a loaded and a stripped package, `clone()`; a `w:date` or `dateUtc` with no offset; and section 7's, a malformed one read as Word reads it and one that doesn't exist no date to either reader, kept as written,
`duplicate-entries.test.mjs` CR-024's: a package holding two entries of one name, each store, the option (`repair: 'word'` since CR-031, `duplicate_entries` refused on `Texts.of`), the warning and the save, and Word check 75's saves (`test/check75/`, with a SHA-1 manifest; `test/fixtures/check75/build.mjs` builds the files, git-ignored); and section 9's, more than one officeDocument relationship, held to Word 365's first-open saves of docx4j's probes (`test/package-wiring/`, copied unedited with a SHA-1 manifest, outside `fixtures/`),
`repeated-containers.test.mjs` CR-028 phase 2's: docx4j 17.3.6's `repeated/` (`test/repeated-containers/`, all 326 files, the sources beside Word's saves and texts, copied unedited with a SHA-1 manifest), docx4j's `RepeatedChildrenTest` comparisons on this package's saves (the properties, sections, merges, references), the text model, `Body.text`, `Paragraph` and `Font` on each source held to the same readers on Word's save, every load route, the part unchanged since its read, the save unrefused and stable, a write, `insertOoxml`'s fragment; the `mc` roots (phase 1), the nested bodies' sections (D12), a part only a later reference named kept, and D7's footer pinned,
`touching-tables.test.mjs` CR-038's: the five Word rounds in `test/touching-tables/` (phase 0's `results/`, 0b's `results-0b/`, the delete round's `results-delete/`, the split round's `results-split/` and section 7.14's `results-header-rows/`, each with a SHA-1 manifest; `gold-w19/`, docx4j's probes under docx4j-76's leave; the `build*.mjs` scripts write every input and script byte for byte, held to the SHA-1s Word was given), each job's own script run through the Word shim and held to Word's report, `insertTable`'s saves to Word's, R3 by docx4j `TouchingTablesTest`'s decision cases, a joined table's every member, and `joinTables`, `splitTableAt` and `deleteParagraphBetweenTables` held to Word's saves; Word's own differences (its save's and `getOoxml`'s normalising, D4, D8) pinned (section 7.13); `Table.style`, `headerRowCount`, `isHeader` and `insertTable`'s form held to Word's, with the header rows round's `results-header-rows/` (section 7.14),
`table-shading.test.mjs` CR-002 section 67's: the portfolio's Office JS round core-ts-table-shading (`test/table-shading/`, each job's script, Word's report and save, with a SHA-1 manifest and `build.mjs`), each answered job's own script run through the Word shim on the same template and held to Word's getters, sets and save, the tracked records to Word's that change something, every clear (WD-004 in Word) to E1, and the one known difference, `cells` counting a merge's continuation, pinned,
`sections.test.mjs` CR-002 section 69's: the round core-ts-headers (`test/headers-footers/`: `build.mjs` writes what Word was given, `results/` Word's reports and saves with a SHA-1 manifest), each job's script through the shim held to Word's report and save, and the API's own rules; and section 71's, the round core-ts-header-link (`build-link.mjs`, `link/README.md` the trusted script's spec, `results-link/`), each case's steps held to Word's readings and saves, linking again left out,
`style-ids.test.mjs` CR-002 section 72's: docx4j's `ActivateStyleOtherIdsTest` mirrored on its five documents, a file of German Word's, and docx4j's rounds styleids-w2 and styleids-w3 (a copied list style) with Word's saves, and this package's own output through the round core-ts-own-styles (`own/`, section 72.8) (`test/style-ids/`, copied unedited with a SHA-1 manifest): each of the 164 built-ins ensured on both German documents, one default of each type and nothing dangling; the writers' and comments' styles; `idFor`; the ids chosen for a list style's list; a copied list style's bullet,
`word-defaults.test.mjs` CR-039's: docx4j's `DocumentDefaultsTest` and `StyleFallbacksTest` mirrored on its 59 probes (`test/word-defaults/docx4j/`, copied unedited with a SHA-1 manifest) and its `ThemelessScriptFontsTest` on Word check 85's ten (`build.mjs`, Word's saves in `check85/`), through the resolver, the fonts in use, `Font` and `Paragraph`, held to what Word drew,
`table-rules.test.mjs` CR-002 section 55's: docx4j's `TableRulesTest` ported, and each edit that could leave a cell without a
last paragraph, untracked and tracked, accepted and rejected (check 52's cases 86 to 95 are held to Word's in `ranges.test.mjs`),
`platform-tests-adapter.test.mjs` CR-023's: the docx-platform-tests adapter's operations on documents made there, what it declines, its exit codes, and the evaluator on scenarios of our own,
`examples.test.mjs` runs every example in a child process and asserts a line of its
output); helpers in `test/helpers.mjs` (`plain()` strips `PARENT` for deep equality). Fixtures under `test/fixtures/` are from docx4j's
`docx4j-core-tests` resources; `test/README.md` lists them and holds the manual Word acceptance
checklist. The contract: untouched parts byte-identical after a round trip, re-marshalled parts
deep-equal after reload, flat OPC through the objects package's `unmarshalPackage` and back.
A defect in a dependency is recorded as a test that **asserts the broken behaviour**, with the
upstream commit in a comment, never as a skip: the arriving fix then announces itself by failing
that assertion (CR-001 section 19).
`test/golden/` holds 62 JSON goldens - what **docx4j itself** answers for each fixture
(effective properties, style resolutions, table styles and contexts, each table paragraph's
in-context properties, list labels and counters, the document font of every character), written by the Maven harness in `test/java/` and compared by
`test/parity.test.mjs`, which unmarshals both sides and deep-equals object trees, never text.
Regenerate by hand (build docx4j, then `mvn -q -o compile exec:java -Dfixtures=../fixtures
-Dout=../golden -Ddocx4j.commit=<hash>` in `test/java`; each README says more);
`.github/workflows/parity.yml` does it weekly against docx4j's head and opens a pull request
when an answer moves. Parity is zero differences, but for those `parity.test.mjs` pins
in `KNOWN_DIFFERENCES` (docx4j `2c7c2707f`, a `w:tblStyle` naming no table style, not ported). The 62 property goldens are cut from docx4j 17.3.9
since CR-039 (2026-12-29); the text ones from `0a0b8e703` since CR-012 section 33; the others are still 17.3.6's. `test/golden/xpath/` is CR-006's oracle: what
docx4j's `getJAXBNodesViaXPath` selects for 47 expressions per fixture, made by the same Maven
project's `XPathHarness` (`-Dexec.mainClass=org.docx4j.parity.XPathHarness`) and compared by
`test/xpath-parity.test.mjs`. `test/golden/revisions/` is CR-011's: what docx4j's
`org.docx4j.model.revisions` (its CR-043) lists of each of the 96 fixtures with revision markup, at
any depth, and what each resolve-all leaves, with and without a filter, tracked changes and (harness
version 2, CR-002 section 54) comments (`RevisionsHarness`, in UTC; a golden's path mirrors its
fixture's; recorded from the docx4j 17.3.6 release, `4afcf4be8`), compared by
`test/revisions-parity.test.mjs`. `test/golden/text/` is CR-012 phase 6's: what docx4j's `org.docx4j.model.text`
(`Texts.of`, `PlainText.of`) answers for each of the 338 committed documents under `test/fixtures/` and `test/text-extraction/`,
in four readings (the three views, and every story and optional item included), as the block model and the plain text
(`TextHarness` version 3, cut from docx4j `0a0b8e703` on `VERSION_17_3_10`, CR-012 section 33.5, but `17-text-left`, from `b07c6ff2e`, section 35.2, the five section 27.8 names, from `4f78b9c15`, and three of `cr043`'s equations, from `c107a79c3`, CR-001 section 30, from the 17.3.6 release before; it leaves out what the suite's own tables hold, `NO_GOLDEN`; `-Dfixtures=../fixtures,../text-extraction`; a golden's
path is the directory's name and the document's), compared by `test/text-parity.test.mjs` with the runs joined by docx4j's rule
(CR-012 section 15.5), its `PENDING` table setting aside the charts (phase 5c), each required to still differ;
REQ-702's date form, masked until CR-012 section 23.7, now agrees with nothing masked.

## Rules

- ES modules only (`"type": "module"`, `.mts` sources built to `dist/*.mjs` with `.d.mts`). Unlike
  the objects package there are no UMD files here, so `"type": "module"` is fine.
- Public paths are the `exports` map only (`.`, `./opc`, `./parts`, `./packages`, `./model`,
  `./office-js`, `./node`, `./xpath-fonto`, `./html`). Keep them stable; add subpaths deliberately. **`./node` is the only
  one that may import a `node:` builtin** (`DirectoryPartStore`); nothing else under `src/` may,
  so a browser or add-in bundle never sees one. There is no `@types/node`: what that module uses
  is declared in `src/node/node-builtins.d.mts`.
- Names follow docx4j (`OpcPackage`, `WordprocessingMLPackage`, `MainDocumentPart`,
  `RelationshipsPart`, `PropertyResolver`, `Emulator`) so docx4j Java code and documentation
  transfer; where Java conventions read badly in TypeScript use camelCase and note the mapping in
  the class doc comment. Document deliberate departures in the CR that introduces them
  (CR-001 section 12 has Phase A's, sections 15.1 to 15.4 Phase B's).
- The parity goldens are docx4j's answers, not ours: a difference is investigated, and fixed in
  the port unless the Java is plainly wrong, in which case it is reported to docx4j and the
  golden stays.
- Never edit `../docx4j-generated-objects-ts/modules/`; it is generated. A gap in the objects
  facade is fixed there (its own CR and release), then the dependency range is raised here.
  Runtime gaps go to `../jsonix` the same way (CR-001 section 9 lists the known ones).
- Work is proposed as numbered change requests in `docs/change-requests/` (index in its
  `README.md`); record decisions and implementation notes inside the CR. Commit only when asked.

## Related repositories (checked out side by side)

- `../docx4j-generated-objects-ts`: the object model and facade this package builds on; its
  `CLAUDE.md` explains what the declarations promise, its `docs/change-requests/` holds the
  facade CRs (CR-001: the namespace prefix table). Content is built with its generated
  factories: `el/org_docx4j_wml` (`el.p`, `el.r`, `el.t`: `{ name, value }` pairs with
  `TYPE_NAME`) and `factory/org_docx4j_wml` (`createP(init?)`, `createRT`, `createPElement`);
  never write qualified names by hand.
- `../jsonix`: the `@docx4j/jsonix` runtime; the npm package is `nodejs/scripts`, typings in
  `nodejs/scripts/types/main.d.ts`.
- `../jsonix-schema-compiler`: generates the objects package's `modules/`; only relevant when a
  gap turns out to be in the generated declarations rather than the facade.
- `../docx4j`: the Java original. Releases live on `VERSION_x_y_z` branches (`master` is old);
  CR-001 was written against `VERSION_17_1_1`, renamed `VERSION_17_2_0` on 2026-09-21 when 17.1.1
  became the 17.2.0 release; development moved to `VERSION_17_3_0` on 2026-09-27 when 17.2.1 was
  released, to `VERSION_17_3_1` on 2026-10-02 when 17.3.0 was released (tag `docx4j-17.3.0`,
  `883a08e07`), to `VERSION_17_3_2` on 2026-10-07 when 17.3.1 was released (tag `docx4j-17.3.1`,
  `5cf47d752`; 17.3.1 ships CR-030, the table context, and otherwise PDF-side work that changes no
  XML), to `VERSION_17_3_3` on 2026-10-09 when 17.3.2 was released (tag `docx4j-17.3.2`,
  `856afc5da`), to `VERSION_17_3_4` on 2026-10-17 when 17.3.3 was released (tag `docx4j-17.3.3`,
  `c95b55be6`; 17.3.3 ships CR-043, the tracked-changes API this package's CR-011 follows), to
  `VERSION_17_3_5` on 2026-10-22 when 17.3.4 was released (tag `docx4j-17.3.4`, `8f455ebab`; 17.3.4 ships
  CR-046, the text model this package's CR-012 follows), to `VERSION_17_3_6` on 2026-11-01 when 17.3.5
  was released (tag `docx4j-17.3.5`, `64fae4cd0`), and to `VERSION_17_3_7` on 2026-11-08 when 17.3.6 was
  released (tag `docx4j-17.3.6`, `4afcf4be8`; 17.3.6 ships `RepairMode`, docx4j CR-075, which this package's
  CR-031 follows), then released 17.3.7 (2026-11-28, `6bd641973`), 17.3.8 (2026-12-06, `568acb417`) and 17.3.9
  (2026-12-17, `788512ca3`), development now on `VERSION_17_3_10`. The parity workflow checks out `VERSION_17_3_10`
  (since 2026-12-23, CR-001 section 28; it stayed on `VERSION_17_3_7` past that branch's release until then), and
  `test/java/pom.xml` resolves the 17.3.6 release for a hand-run (the workflow reads docx4j's
  `<revision>` instead), the release every golden but the 62 property ones and the text ones (`0a0b8e703`, CR-012 section 33.5) is cut from (CR-001 section 27). The classes being
  ported are under `docx4j-core/src/main/java/org/docx4j/`: `openpackaging/` (`io3/` for
  Load3/Save and `io3/stores/` for `PartStore`, `parts/relationships/` for `RelationshipsPart`
  and `Namespaces`, `contenttype/`, `packages/`), `model/PropertyResolver.java`,
  `model/listnumbering/`, `model/styles/` (`StyleUtil`, `PropertyCatalogue`), `fonts/`;
  `jaxb/McSelection.java` and `McMode.java` are the `mc:AlternateContent` reference (CR-021),
  `jaxb/mc-preprocessor.xslt` the load-time one. The schemas are `xsd/ROOT.xsd`. Phase B was
  ported against `7fba7a150`; the goldens recorded `a8d20c1cc` (then `VERSION_17_3_0`, refreshed by
  the weekly workflow on 2026-09-28 with every answer unchanged) until CR-007, then `0349796f9`
  (`VERSION_17_3_1`, CR-030 D11), then `856afc5da`, the 17.3.2 release from Maven Central (CR-001
  section 22), then `2e381ef26` (`VERSION_17_3_3`, CR-034's colour merge, CR-008 section 6), then
  `c95b55be6`, the 17.3.3 release from Maven Central (CR-011 phase 0: no answer moved), then
  `8f455ebab`, the 17.3.4 release (CR-012 phase 6: no answer moved), then `5163c2986`
  (`VERSION_17_3_5`, pushed; CR-015 section 11: docx4j `82c64bf14` reads `w:framePr`'s `anchorLock` as
  stated, which moved eight answers, ported; CR-060 and CR-061 moved none), and then `4afcf4be8`,
  the 17.3.6 release, every golden alike, which all but the property goldens (17.3.9, `788512ca3`, CR-039 section 6.1) and the text goldens (`0a0b8e703`, CR-012 section 33.5) still record (CR-001 section 27: no property, XPath or revisions answer moved;
  the text goldens gained `repaired`, and one ink Choice now read as this package already read it),
  harness version 4, which needs docx4j 17.3.1's table context; the project does not compile against
  anything before 17.3.5, whose CR-069 run members `TextHarness` version 2 calls. Build docx4j from the commit you mean to record before regenerating them
  by hand (or resolve a release from Central), and never modify that checkout.

## Portfolio task registry

This repository's change requests are indexed, with their dependencies on work in the other
docx4j repositories, in `../docx4j-portfolio/tasks.yaml` (ids `<repo>/<CR>[.<phase>]`; this
repository's key is `core-ts`).

- When a CR's status changes (a phase lands; a CR is proposed, deferred or abandoned) or its
  dependencies change, the matching entry in `tasks.yaml` changes in the same session (`status`,
  `depends_on`; a new entry for a new CR or phase).
- Since 2026-10-17 (Jason) this repository does not edit `../docx4j-portfolio/tasks.yaml`,
  `scripts/status-snapshots.yaml` or `docs/dependencies.md` itself. Send the change to the session
  working in `../docx4j-portfolio` (find it with ListAgents by that directory, not by its name's
  suffix, which changes): the entry id, the new `status`, `depends_on` and `notes` (or the whole
  entry), and any CR Status line to re-baseline. That session applies it, runs `tasks.py check`,
  `graph` and `accept`, and commits.
- Only when no session is running in `../docx4j-portfolio`, make the change from this session:
  edit the files, run `python3 ../docx4j-portfolio/scripts/tasks.py check` (it reports `CHANGED`
  for each CR whose Status line was edited; once the registry entry agrees, `tasks.py accept`,
  which baselines every repository's changed lines, and `tasks.py graph` if dependencies changed),
  and commit there only your own hunks, through a temporary index from `HEAD`, never the shared
  index.
- Before starting a CR or phase, check `python3 ../docx4j-portfolio/scripts/tasks.py blocked`: it
  may be waiting on work in another repository. The portfolio rule of 2026-09-15 (XSL-FO fidelity
  work in `../docx4j` before porting docx4j code) was lifted for CR-001 Phase B on 2026-09-19
  (section 14.5); the editor (`../docx4j-ts-editor`) waits on phases here.
