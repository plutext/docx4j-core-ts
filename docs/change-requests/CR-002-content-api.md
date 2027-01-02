# CR-002: A content API in the shape of Office JS, over the docx4j tree

**Status:** Phases B and D implemented 2026-09-10 (section 7); phase A implemented 2026-09-10 as objects CR-002; phases C, G and I implemented 2026-09-15 (sections 8, 9 and 10); phases E and F implemented 2026-09-16 (sections 12 and 13; section 11 corrects `style` / `styleBuiltIn`); phase H implemented 2026-09-19 (section 17); section 16: `Font` and `Paragraph` reads effective since 2026-09-19 (CR-001 Phase B). Sections 19 to 21: the list definition verbs off the package, `Range.hyperlink`, and XPath readiness per document, 2026-09-25. Sections 22 to 27: requests from the editor, each with a review note; sections 28 and 29 its E4.c requests and two answers, 2026-09-27. Sections 22, 24, 26, 28.1 to 28.3 and section 27's located error implemented 2026-09-27 as the release section 30 costed and Jason scoped, with CR-006, fixed after a review of it (section 31), and **released as 0.2.0** the same day. Not in that release: section 25 (a new hyperlink's `Hyperlink` style), which this line called implemented from 2026-09-26 until the editor found otherwise on 0.2.0 - it was **implemented and released in 0.2.1** (2026-09-28), after its check in Word (section 25; `test/README.md` check 15), with a defect in the same setter fixed; section 33's (`parseXml` in a browser) fixed in 0.2.1 as well, section 32's item 2 (a stale `xml:space`) fixed in 0.2.1 at the editor's request, item 1's grapheme filter released in 0.2.2 (its wildcard code-point half waiting on check 58 since 2026-10-23), and item 3 not scheduled then, done since by CR-012 phase 4 and CR-014 phase 3 (recorded 2026-10-23); section 27's strict `setXml` (the editor's split design covers it); and section 29's move fix, from Word's Review tab (`test/README.md` check 18), released in 0.2.2 (2026-09-28) with section 25's case F, section 32 item 1 and section 34 (`noteAnnotationIds` and the exported `highestAnnotationId`, the editor's requests). Phase J **deferred** 2026-09-25 (section 18: list labels over a tree; proposed 2026-09-24 at the editor's request, which no longer needs it). Implemented since 0.2.2 and **released as 0.3.0** (2026-09-29; a minor version, the listing and dates being visible changes); section 37, the editor's findings on 0.3.0 (a replacement inside another's insertion, `styles.ensure` of the comment styles, content nested in an insertion left untracked, with `insertOoxml` into a paragraph untracked and a table left without rows), implemented 2026-09-29 and **released in 0.3.1** (2026-10-02). In 0.3.0: section 25's merge of a new link's identical runs (case F) and its refusal of a link set at a caret (check 19), and section 29's fixes A to E from checks 20 and 21 - typed text splits a revision, an edited move is rejected with its destination's edits, an orphan destination is kept, a half without range markers resolved as an insertion or deletion and the rest of a broken move dissolved into them - and fix F from checks 22 and 23, touching insertions or deletions by one author listed and resolved as one change, as Office JS lists them; all 2026-09-28; and a revision's date, and a comment's, read and written as Word means them (section 29, found by check 23, Jason's decisions); and a rejected list paragraph's indent dropped where its level gives it, as Word does (section 29, check 18); and the editor's C5 findings - a joined paragraph's id, "all" leaving changes listed, an empty `w:trPr` (section 29). Checks 24 and 26: formatting changed back, run or paragraph, leaves no change, as Word does (section 29). Section 35, the tracked changes the engine did not list (section, table, grid, row, cell, a mark's run properties), and section 36, a comment's entry for markers the caller placed (`addCommentEntry`) and an empty range's comment markers as Word writes them, both implemented 2026-09-29 at the editor's request, **released in 0.3.0**. Section 37, the editor's findings on 0.3.0 (items 1 to 6, 2026-09-29; item 7 from Word checks 30 and 31, 2026-09-30 and 2026-10-01), and section 38, the editor's Word 2010 and 15 measurements with check 32's corrections (2026-09-30 to 2026-10-02), **released as 0.3.1** (2026-10-02). Section 38 item 2's carry withdrawn for a whole paragraph (Word check 33), section 39 (mapping takes the node's value, check 34) and section 40 (the editor's three requests from check 35, with check 36 and `@docx4j/generated-objects-ts` `^0.3.1`), **released as 0.3.2** (2026-10-04). Section 41 (`styles.ensure` falling back to Word's built-ins from docx4j's `KnownStyles.xml`) and section 42 (columns added and removed in Word's three layout modes, checks 39 to 41), implemented 2026-10-09, **released as 0.4.0** the same day with CR-005 sections 8 and 9. Section 43 (`Range.hyperlink` and `insertContentControl` refuse before changing anything, 2026-10-12) and sections 44 to 47 (accepting and rejecting: an inserted field as one change, a note gone with its reference, a bookmark gone whole, the parts only removed content referenced, pictures inserted and deleted under tracking; 2026-10-16 and 2026-10-17), implemented, **released in 0.5.0** (2026-10-19). Sections 48 to 51 (2026-10-18, the gaps sections 45 to 47 recorded, fixed before the next release at Jason's word): a picture's place in the text model, so a deletion takes the pictures in its span; `acceptAllRevisions` and `rejectAllRevisions` over every story; what a removed note or comment held going with it; and revisions inside equations. Implemented, **released in 0.5.0**. Section 52 (2026-10-18, from Word checks 43 to 47): an SVG picture's `getBase64` gives its SVG, as Office JS does, and `imageFormat` `Svg` (a departure: Office JS gives `null`); the picture binding changes a blip as Word does (effects kept; a raster value takes the `svgBlip` away, an SVG goes under it). Implemented, **released in 0.5.0**. Section 53 (2026-10-20, from CR-011's D4): a `TrackedChange` view whose record is gone, its change resolved by itself or by another verb, does nothing, where before most kinds acted again on what stood in its place. Implemented 2026-10-20, with `accept()` and `reject()` returning whether they acted (Jason, the editor's request), released in 0.6.0. Section 54 (2026-10-21, the port of docx4j CR-043 section 15): a comment whose range a resolution empties goes whole wherever its markers were, its range across paragraphs too, and with the last comment the comment parts, as Word 365 does; the revisions goldens record each resolution's comments (harness version 2). Implemented 2026-10-21, released in 0.6.0. Section 55 (2026-10-22, docx4j `18a3a31f4`'s measured table rule): a cell's last block, as Word reads it, must be a paragraph; nine edits here can break it, leaving an empty cell or one ending in a table (section 55.2). Proposed; D1 to D4 decided 2026-10-22 as recommended (repair at the edit, Word's shape once measured in check 52, inserted content's cells too, a file read as it is); check 52 run the same day: Word keeps a cell's last paragraph, emptied, with its properties, and under tracking deletes its text, not its mark (section 55.6). Implemented 2026-10-23 (section 55.7), released in 0.6.0: `tableRules.mts` (docx4j's `TableRules`), the edits keeping a cell's last paragraph as Word does and docx4j's repair elsewhere, check 52's cases 86 to 95 held to Word's run, save and Accept All. Section 56 (2026-10-22, docx4j `f62314d3b`'s nominal-date rule): a bound date's day, its `w:fullDate` and the reverse no longer depend on the machine's time zone, and `formatDate` formats a date's UTC fields. Implemented 2026-10-22, released in 0.6.0. Section 57 (2026-10-22, from check 53): an intentional departure, recorded. Office JS reads a paragraph after a nested table in a cell, unless it is Normal, as style `Other`; this package reads its own style. Sections 58 and 59 (2026-10-22, from check 53): proposed, to schedule later (section 58's two measurements in check 58, run 2026-10-23: the listing kept, K1, section 58.1); a paragraph's tracked changes as its parts of each change, and `Font` reads where runs differ, an automatic colour and an empty paragraph. Section 59 implemented 2026-10-23 (section 59.1; Office JS's types kept, Jason), released in 0.6.0: `Font` reads every run in scope, `null` where they differ, an empty paragraph its mark, an automatic colour `#000000`; the theme colour is CR-008 phase 2's. Section 60 (2026-10-23, from docx4j-python's report): proposed. The text writers put Office JS's characters (U+000B, U+000C, U+000E, U+001E, U+001F, U+0002) into a `w:t`, where they are not XML 1.0, and a bound control's break into its custom XML node; each is to become the element it reads as, U+0002 and the other excluded characters refused, with a guard at save. D1 to D5 decided 2026-10-23 as recommended (section 60.1); check 55, Word's writers, written and run the same day (sections 60.2 and 60.3): Word turns the characters into their elements, makes paragraphs of `\n` and `\r` in `insertText` and comments, and drops U+0002, U+0001 and U+0007. E1 to E4 decided the same day as recommended (section 60.4): `insertText` makes paragraphs, `insertParagraph` departs (a `w:br`, a `w:cr`), the excluded characters are dropped, and check 55b measures the bound controls. Check 55b run the same day (section 60.6): `contentControls` lists no plain-text control in Word, `getContentControls` finds them; a bound control's break goes to its node as `\r\n` and a non-breaking hyphen as `-`; F1 to F4 and G1 decided the same day as recommended (section 60.7). Implemented 2026-10-23 (section 60.8), released in 0.6.0. Section 61 (2026-10-23, from docx4j-python's Word check): proposed. Word can't open a file holding a bound block control with no type and two paragraphs, and this package writes one when `insertParagraph` adds a paragraph to such a control; a write that would give a bound plain-text block control a second block is to be refused, after check 56. D1 to D4 decided the same day as recommended (section 61.1); check 56 written and run the same day (sections 61.2 and 61.3): Word can't open a second block in any bound block control, `w:richText` and a table too, reads them all as plain text, refuses `insertTable` (`InvalidArgument`) and `insertOoxml` (`GeneralException`), and its own `insertParagraph` into a multi-line one writes a file it can't open. H1 to H4 decided the same day as recommended (section 61.4): every bound block control, `insertParagraph` Word's where readable, Word's error codes, `PlainText` reported. Implemented 2026-10-23 (section 61.5), released in 0.6.0. Section 61.6 (the same day, from docx4j-python's review): `applyBindings` over a bound block control holding more than one block writes one paragraph, as docx4j's `bind.xslt` does, and `setMapping` refuses to bind a plain-text block control holding more. Section 62 (2026-10-23, docx4j-python's review, items B2 and B11: a paragraph break inside a field's result, and a tracked delete of an equation): check 57 written the same day (section 62.1) and run in Word 365 (section 62.2); implemented the same day (section 62.3): a paragraph break inside a `w:fldSimple` makes it a complex field and splits it (D1), a tracked deletion takes an equation in Word's form (D2), Accept All takes an equation left empty (F1), and Word's form of a deleted equation reads as deleted (F2), each as Word 365 does in check 57. Section 63 (2026-10-24, from docx4j-python's port of CR-012 section 18): writing into a content control showing its placeholder; check 63 written and run the same day (sections 63.1 and 63.2): every text write into the control replaces the placeholder and clears the flag but the control's `insertParagraph`, the Placeholder Text style kept in a rich text control, and a Replace or delete over a run-level control takes it; this package differs in 44 of the 52 writes, three defects among them (F1 to F3). D1 to D7 proposed (section 63.3). Check 64 written and run the same day (sections 63.4 and 63.5): on controls in Word's own form (`w:placeholder` and a glossary entry) every write takes the placeholder away, plain, recorded under tracking as an insertion only, and reaches a bound control's node, so check 63's oddities come of the bare form docx4j and this package write; decisions revised (section 63.6), D8 proposed: write placeholders in Word's form; D1 to D8 decided the same day as recommended, not implemented; check 65 (what Word needs of D8's form: the reference alone, or a glossary of one part) written the same day (section 63.7) and run 2026-10-25 (section 63.8): the reference gives Word's form while the file is open, but Word's save keeps it only where the glossary holds the entry, and a glossary of the document part alone loses the Placeholder Text style; D8 settled by it, D9 (how much glossary to write) proposed (section 63.9); check 66, D9's two options given to Word, written and run 2026-10-25 (sections 63.10 and 63.11): the glossary document and styles parts do what Word's six do, the style and every reference kept through the run, a reopening and typing; D9 (a) decided the same day (Jason). Check 63 had run in Design Mode (sections 63.13 to 63.16: check 67, and check 63 again with it off): the bare form writes as Word's form, and D1, D2 (b), D3's tracked markup, D5 and D10 (Word's five-space filler) were decided as Word and implemented the same day (section 63.17). Implemented 2026-10-25 (section 63.12, `020c039`), released in 0.6.0: every text write into a control showing its placeholder as Word's, by form; a whole control under a Replace or delete taken, in Word's tracked markup; placeholders written in Word's form, `placeholderText` reading the glossary entry, and the glossary written on save. Through the Word shim every write of checks 63, 64 and 66 is Word's, and of 65 all but 65b's case 9; a tracked `insertParagraph('After')`'s mark, found on the way, is issue #4. Sections 53 to 63 **released in 0.6.0** (2026-10-25). Section 64 (2026-10-26, the editor's findings on 0.6.0's search, found building its Finder across marks): a mark tracked as moved from reads as nothing in Word's default view, as its runs do; a cell's paragraph finds its cell through row-level controls nested to any depth (a repeating section's items), so a wildcard search no longer crosses a table's edge there; and a search's character boundaries are found a stretch between control characters at a time, so a search across a long body costs what its paragraphs' do. Implemented 2026-10-26, released in 0.7.0 (2026-11-09). Section 65 (2026-10-26, Jason, from docx4j CR-066's round 5: Word 365 keeps each integer attribute in 16 bits and reads a value past that wrapped, with no error): the measurement setters write a value only where Word stores its attribute as written, else `InvalidArgument` naming the range and what Word would read (Jason: "yes, Guard the setters"); check 71 written, what Office JS's own setters do there. Implemented 2026-10-26, released in 0.7.0 (2026-11-09). Check 71 run the same day (section 65.5): Word's own indent and cell-width setters wrap in 16 bits as its reader does, and its spacing, line, list and font setters refuse with `InvalidArgument` at Word's own limits, below storage; `setLevelIndents`' label indent, read as an absolute position until then, is relative, as Word's (fixed); D1 and D2 proposed. D1 and D2 decided 2026-10-27 as recommended (section 65.8); check 71b, Word's own limits, written and run the same day (section 65.9): spacing 0 to 1584 pt, a line 0.75 to 1584 pt under an auto rule, a list's text indent short of 1584 pt either way, a font 1 to 1638 pt after rounding, taken as the five setters' policy (D2 implemented), and `lineSpacing` writes Word's auto rule where it had written exact (fixed). Released in 0.7.0 (2026-11-09). Section 67 (2026-11-15 to 2026-11-18, the editor's request on Jason's word): Office JS `shadingColor` on `Table`, `TableRow` and `TableCell`, as Word 365 writes and reads it in the portfolio's Office JS round `core-ts-table-shading` (section 67.3); a clear, which Word fails on (WD-004), takes the cells' own shading away, and a tracked write records only what changes (E1 to E5, Jason). Implemented 2026-11-18 (section 67.4), released in 0.9.0 (2026-11-18). Section 69 (sections, `getHeader` and `getFooter`; Jason, 2026-12-29: "let's make a real getHeader/getFooter") implemented the same day to Word's own answers, the round core-ts-headers (sections 69.5 and 69.6), released in 0.10.0 (2027-01-02). Section 70 (2026-12-29): a built-in list style that `styles.ensure` adds brings Word's list for it, at ids the document doesn't use (docx4j CR-103's rule), and TOC Heading keeps its `w:numId` 0. Implemented, released in 0.10.0 (2027-01-02). Section 71 (2026-12-29): `Section.isHeaderLinked` and `unlinkHeader`, and the same for footers, Word's Link to Previous, which Office JS lacks, to Word's answers in the round core-ts-header-link. Implemented, released in 0.10.0 (2027-01-02). Section 72 (2026-12-29): `styles.ensure` in a document that has Word's built-in styles under other ids, as German Word writes them, uses the document's own, where it added a second Normal beside it; `styles.idFor`; and the ids of the lists that list styles bring can be chosen. Implemented, released in 0.10.0 (2027-01-02). Section 73 (2026-12-30): a bound control round more than one value's place, a table row, several cells, a table of several, a cell holding a table or other controls, is left as it is in both directions, with a note; one round a cell is held to one paragraph; every edit in a bound cell reaches the data or is refused; and XHTML goes into the cell it is bound round (docx4j's CR-106, docx4j-python's CR-049 and the portfolio's policy of 2026-12-30). Implemented, released in 0.10.0 (2027-01-02). Section 74 (2026-12-30): an XPath that gives a value and no nodes, an OpenDoPE position condition's, an empty XHTML value, and an XPath that can't be evaluated no longer stop a whole document being filled. Implemented, released in 0.10.0 (2027-01-02). Section 75 (2026-12-30): a bound check box ticked for exactly `true` or `1`, as Word ticks it; rich text bound by `w15:dataBinding` to text edited as a value, its second paragraph refused; no control put in one bound to a value, or bound round another (the portfolio's policy, its rules 1, 2 and 8). Implemented, released in 0.10.0 (2027-01-02). Section 76 (2026-12-30): a tracked deletion was its own parent, so an edit after a tracked replacement could loop for ever, in 0.6.0 to 0.9.0. Fixed, released in 0.10.0 (2027-01-02). Section 77 (2026-12-30): a bookmark, a comment's range or an editing permission round the text a fill replaces, or reaching out of it, is kept round the new value; one on part of the text goes whole, with a note, a comment with its entry, as in Word's own refresh. Implemented, released in 0.10.0 (2027-01-02). Section 78 (2026-12-31): `setDate` sets a date control's date, its text and its linked data together. Implemented, released in 0.10.0 (2027-01-02).
**Depends on:** CR-001 Phase A (parts and packages; implemented). The tree-level half depends on
an objects-package CR (its CR-002, proposed below) because it needs only the object model.
**Counterpart:** docx4j `MainDocumentPart.addParagraphOfText` / `addStyledParagraphOfText` /
`addObject` / `getContent`, `XmlUtils.unmarshalString` and `W_NAMESPACE_DECLARATION`,
`TraversalUtil`, `ClassFinder`, `TextUtils`, `org.docx4j.wml.ObjectFactory`; and the tool surface
of `plutext/docx4j-mcp`.
**Editor references:** "CR-003" below is the web editor design, which moved to
`plutext/docx4j-ts-editor` as `docs/change-requests/ED-001-web-editor.md` with its section numbers unchanged.

## 1. Why

The README's Hello World is honest and low-level:

```ts
body.content.push(w('p', { content: [w('r', { content: [w('t', { value: 'Hello World' })] })] }));
```

Three things make it heavier than it should be. Every element is a `{ name, value }` pair, so
the user writes the qualified name of `w:p`, `w:r` and `w:t` by hand. The tree is the whole
API: there is no "add a paragraph" and no "find the paragraph that says X". And an XML snippet,
the most natural input for anyone who has seen a docx, needs its `xmlns:w` declaration and,
once unmarshalled, a `deepCopy(value, parent)` to get its parent pointer right.

This CR also covers custom XML parts, XML mapping and typed content controls, which
WordApiDesktop 1.3 (August 2026) brought to add-ins and which docx4j has always had; see 3.5.

Two kinds of consumer are in view. A **developer** who knows Word documents and wants the
common operations to read the way they do in docx4j, python-docx or Office JS. An **agent**
(Claude Code through an MCP server, or code an LLM writes against this package) that wants
few operations, string in and string out, stable addresses for "the third paragraph", and no
way to produce an invalid tree by accident.

## 2. What others do

| Library | Building | Reading and editing | Shape |
|---|---|---|---|
| docx4j (Java) | `mdp.addParagraphOfText("x")`, `addStyledParagraphOfText("Heading1","x")`, `addObject(o)`; `XmlUtils.unmarshalString(xml)` with `W_NAMESPACE_DECLARATION` | `mdp.getContent()`, `TraversalUtil` / `ClassFinder`, XPath via `getJAXBNodesViaXPath`, `TextUtils.extractText` | methods on the part; the tree everywhere else |
| Office JS (Word add-ins) | `body.insertParagraph(text, "End")`, `insertText`, `insertOoxml(ooxml, "Replace")`, `insertHtml`, `insertTable(r, c, "Start", values)` | `body.paragraphs`, `body.text`, `body.search(text, options)` returning ranges, `getOoxml()` | fluent proxies with insert locations `Start` / `End` / `Replace` / `Before` / `After` |
| docx (docx.js) | `new Document({ sections: [{ children: [new Paragraph({ children: [new TextRun("Hello")] })] }] })`, then `Packer` | none: write-only | constructor tree, options objects |
| python-docx | `document.add_paragraph("x", style="Heading 1")`, `paragraph.add_run("bold").bold = True` | `document.paragraphs`, `paragraph.text`, `paragraph.runs` | methods on document and paragraph, properties for formatting |
| Open XML SDK (.NET) | `body.AppendChild(new Paragraph(new Run(new Text("x"))))` | LINQ over `Descendants<Paragraph>()`, `InnerText` | typed DOM |
| Office-Word-MCP-Server (GongRzhe) | `add_paragraph(file, text, style)`, `add_heading(file, text, level)`, `add_table(file, rows, cols, data)`, `add_picture`, `insert_line_or_paragraph_near_text(file, target_text, line_text, position)` | `get_document_text`, `get_document_outline`, `get_paragraph_text_from_document(file, index)`, `find_text_in_document`, `search_and_replace`, `format_text(file, paragraph_index, start, end, bold, ...)`, `delete_paragraph(file, index)` | flat tools: text in, text out, paragraph index as the address |
| docx4j-mcp (this project) | `markdown_to_docx`, `html_to_docx`, `fill_template` | `docx_to_markdown`, `extract_text`, `describe_template` | whole-document conversions; no in-place editing yet |

Two observations. Every developer-facing library converges on the same handful of verbs on the
body or the part: add a paragraph of text (with a style), add a table, add an image, insert at
start or end or relative to something, list paragraphs, get text, search. The agent-facing
servers converge on the same verbs plus **addresses** (a paragraph index, or "near this
text") and **string payloads** (text, markdown, HTML, OOXML). Nothing here needs to be
imitated; the convergence is what matters, and it maps almost one to one onto docx4j's own
`MainDocumentPart` helpers plus Office JS's insert locations.

## 3. Design: the shape of Office JS, over the docx4j tree

Decision (2026-09-10): where Office JS has a name or a shape for an operation, this API uses
it. The package is meant to be used next to Word add-ins, so a body, a paragraph, a range, a
table and an insert location should mean the same thing on both sides of `getOoxml()`. Two
further reasons: Office JS is the most documented Word content API there is, so an agent
writing code against this package already knows the vocabulary; and a **structural subset** of
`Word.Body`, `Word.Paragraph`, `Word.Range` and `Word.Table` lets one function run unchanged
against a live document in Word and against a package here. docx4j's own helper names
(`addParagraphOfText`, `addStyledParagraphOfText`, `addObject`, `getContent`) stay as thin
aliases, since docx4j Java users expect them and they cost nothing. This is a deliberate
departure from "names follow docx4j": docx4j-core has no content API to follow beyond those
four methods, and CR-001 section 11.6 allows departures when the Java reads badly here.

What is mimicked is the **object model and the method surface**, not the execution model.
Office JS proxies are batched and resolved by `context.sync()`, with `load()` before a
property is readable. Here everything is in memory: properties are plain, methods act at once,
and only what marshals or unmarshals (`getOoxml`, `insertOoxml`) is asynchronous. Office JS
code ported here drops its `load` / `sync` lines and gains nothing else to learn.

### 3.1 The surface (this package, `src/model/content/`)

```ts
// Word.Body (a subset): on WordprocessingMLPackage.body, and on any part whose root has a
// content list (main document, headers, footers, footnotes, endnotes, comments, glossary).
interface Body {
  readonly paragraphs: Paragraph[];          // document order; tables descended
  readonly tables: Table[];
  readonly contentControls: ContentControl[];
  readonly text: string;                     // paragraph per line
  insertParagraph(text: string, location: 'Start' | 'End'): Paragraph;
  insertText(text: string, location: 'Start' | 'End' | 'Replace'): Range;
  insertTable(rowCount: number, columnCount: number, location: 'Start' | 'End', values?: string[][]): Table;
  insertBreak(type: 'Page' | 'Line' | 'SectionNext' | 'SectionContinuous', location: 'Start' | 'End'): void;
  insertInlinePictureFromBase64(base64: string, location: 'Start' | 'End'): InlinePicture;  // adds the ImagePart and the relationship
  insertOoxml(ooxml: string, location: 'Start' | 'End' | 'Replace'): Promise<Range>;         // pkg:package, as Word; or a bare w:p / w:tbl fragment (extension)
  search(text: string, options?: { matchCase?: boolean; matchWholeWord?: boolean; matchWildcards?: boolean }): Range[];
  clear(): void;
  getRange(location?: 'Whole' | 'Start' | 'End' | 'Content'): Range;
  getOoxml(): Promise<string>;
  // extensions, not in Office JS
  readonly content: TypedNamedValue[];        // the live tree (docx4j getContent()); sectPr excluded
  insertElement(element: TypedNamedValue, location: 'Start' | 'End' | 'Before' | 'After', target?: Paragraph | Table): void;  // docx4j addObject
  insertXml(xml: string, location: ...): Promise<Range>;   // a w:p / w:tbl fragment, namespaces added for you
}

// Word.Paragraph (a subset)
interface Paragraph {
  text: string;                               // read: runs joined (w:t, w:tab, w:br, w:sym); write: replaces the runs with one
  style: string;                              // the display name ('Heading 1'), as Office JS; setting accepts a name or an id
  styleBuiltIn: string;                       // the Word.Style value ('Heading1'), 'Other' when not built in, as Office JS
  readonly styleId: string;                   // extension: w:pStyle (docx4j's name); also settable
  alignment: 'Left' | 'Centered' | 'Right' | 'Justified' | 'Unknown';
  readonly font: Font;                        // paragraph mark run properties; setting applies to every run
  leftIndent: number; firstLineIndent: number; spaceAfter: number; spaceBefore: number; lineSpacing: number;  // points, as Office JS
  outlineLevel: number;
  readonly parentBody: Body;
  readonly parentTableCell: TableCell | undefined;
  insertText(text: string, location: 'Start' | 'End' | 'Replace'): Range;
  insertParagraph(text: string, location: 'Before' | 'After'): Paragraph;
  insertBreak(type: 'Page' | 'Line', location: 'Before' | 'After' | 'Start' | 'End'): void;
  insertInlinePictureFromBase64(base64: string, location: 'Start' | 'End' | 'Replace'): InlinePicture;
  insertOoxml(ooxml: string, location: 'Before' | 'After' | 'Start' | 'End' | 'Replace'): Promise<Range>;
  search(text: string, options?: SearchOptions): Range[];
  getRange(location?: 'Whole' | 'Start' | 'End' | 'Content'): Range;
  getOoxml(): Promise<string>;
  delete(): void;
  // extensions
  readonly element: TypedNamedValue<P>;       // the tree
  readonly paraId: string | undefined;        // w14:paraId, the stable address (3.3)
}

// Word.Range (a subset): a run of text within one paragraph, or a whole paragraph
interface Range {
  text: string;
  readonly font: Font;
  readonly paragraphs: Paragraph[];
  style: string;
  insertText(text: string, location: 'Before' | 'After' | 'Start' | 'End' | 'Replace'): Range;
  insertParagraph(text: string, location: 'Before' | 'After'): Paragraph;
  insertOoxml(ooxml: string, location: 'Before' | 'After' | 'Replace'): Promise<Range>;
  search(text: string, options?: SearchOptions): Range[];
  delete(): void;
  getOoxml(): Promise<string>;
  // extension: the runs it spans, split at the boundaries when set through font or text
  readonly runs: TypedNamedValue<R>[];
}

// Word.Font (a subset), backed by w:rPr
interface Font {
  bold: boolean; italic: boolean; underline: 'None' | 'Single' | 'Double' | 'Dotted' | 'Wave' | ...; strikeThrough: boolean;
  subscript: boolean; superscript: boolean;
  name: string;          // w:rFonts ascii/hAnsi
  size: number;          // points (w:sz is half-points)
  color: string;         // '#RRGGBB'
  highlightColor: string | null;   // a highlight name or '#RRGGBB' mapped through helpers/wml
}

// Word.Table (a subset), backed by w:tbl
interface Table {
  readonly rowCount: number; readonly rows: TableRow[]; values: string[][];
  style: string; styleBuiltIn: string; headerRowCount: number;
  getCell(rowIndex: number, cellIndex: number): TableCell;
  addRows(location: 'Start' | 'End', rowCount: number, values?: string[][]): TableRow[];
  deleteRows(rowIndex: number, rowCount?: number): void;
  delete(): void;
  readonly element: TypedNamedValue<Tbl>;
}

// Word.ContentControl (a subset), backed by w:sdt: tag, title, text, paragraphs, insertText, delete(keepContent)
```

`insertOoxml` takes what Word's does, a flat OPC `pkg:package` string (the CR-001 container
reads it; the parts it brings, an image say, are added to this package with new relationship
ids and the content is re-targeted). As an extension it also accepts a bare fragment, which
is what `insertXml` is; an agent that already produces OOXML for `insertOoxml` in an add-in
can send the same string here.

The Hello World:

```ts
const pkg = await WordprocessingMLPackage.createPackage({ pageSize: 'A4' });
pkg.body.insertParagraph('Hello World', 'End');
await writeFile('hello.docx', await pkg.save());
```

And the same code against a live document, for comparison:

```ts
await Word.run(async (context) => { context.document.body.insertParagraph('Hello World', 'End'); await context.sync(); });
```

### 3.2 Tree layer (objects package, its CR-002): fragments and constructors

Needs only the object model, so it lives in `@docx4j/generated-objects-ts` (`builders/wml`).
It is what section 3.1 is built on and what an add-in that never loads a package uses on its
own.

```ts
import { wml, p, r, t, tbl, textOf, walk, find } from '@docx4j/generated-objects-ts/builders/wml';

const para = await wml`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Hello</w:t></w:r></w:p>`;
// the standard declarations (the facade's NAMESPACE_PREFIXES) are added, so snippets read as
// they do inside document.xml; docx4j: W_NAMESPACE_DECLARATION. `wml.all` for several siblings.
p([r('Hello, ', { bold: true }), r('world')], { style: 'Heading1' })   // the ObjectFactory the model lacks
t('  two spaces  ')                                                     // xml:space="preserve" for you
textOf(para)                                                            // docx4j TextUtils
walk(root, visitor); find(root, 'org_docx4j_wml.P')                     // TraversalUtil, ClassFinder
```

#### An ObjectFactory for the model? (decided 2026-09-10; landed the same day)

docx4j's `org.docx4j.wml.ObjectFactory` (11.5.15: 10,821 lines) is two things. **375 no-argument
creators** (`createP()`, `createR()`, `createText()`) exist because Java beans need a
constructor call; in TypeScript a typed literal (`const p: P = { ... }`) does that with the
compiler checking the shape, so that half is nearly redundant. The one thing a creator adds is
`TYPE_NAME`, which the unmarshaller sets and a literal does not; new content therefore does
not answer `find(root, 'org_docx4j_wml.P')` unless the author writes `TYPE_NAME` by hand.

The **834 `JAXBElement` wrappers** (`createRT(Text)` for `w:t` in a run, `createBodyPermStart`,
`createSettings(CTSettings)` for the root) are not redundant at all: they are exactly the
`{ name, value }` pairs this CR's section 1 complains about, and in the TypeScript model they
are needed for *more* elements than in Java, because every item of a content array is a
`TypedNamedValue` here (Java put `P` into `Body` directly through `@XmlElements`; here it is
`{ name: w:p, value }`). Nobody should type qualified names by hand, and the mappings already
know every element name and the type it takes in each scope.

Decision: generate it, do not hand-write it. Compiler CR-010 (implemented 2026-09-10 with the
modifications recorded in its sections 8 and 9) emits per module `factory/<module>` and
`el/<module>` in the objects package:

- `factory/org_docx4j_wml`: creators per non-abstract class, `createP(init?)`, setting
  `TYPE_NAME`; wrappers per element declaration under XJC's own squeezed names, so scoped
  ones read as in docx4j (`createRT(value)` for `w:t` in a run) and global ones take an
  `Element` suffix (`createPElement`, `createDocumentElement`), since 28 of WML's 37 global
  element names are also class names.
- `el/org_docx4j_wml`: one wrapper per element name of the module's namespace (170 in WML),
  `el.p(value)`, `el.r(value)`, `el.t(value)`, setting `TYPE_NAME` where the name determines
  the type; `el.sdt` and `el.customXml` (one name, four types) are union-typed and leave it.

The README's Hello World now uses `el`:
`body.content.push(el.p({ content: [el.r({ content: [el.t({ value: 'Hello World' })] })] }))`.
The hand-written `p()`, `r()`, `t()`, `tbl()` of 3.2 are therefore the *text-in* sugar only
(`p('Hello')` makes the run and the text, `t('  x ')` sets `xml:space`), built on `el`, and
`wml\`...\`` stays the string route.

### 3.3 Addresses and the agent surface

Office JS addresses content by object identity within one `context.sync()`; an agent across
tool calls needs something serialisable. Three address forms, accepted wherever a
`Paragraph | Table` target is, and returned by `outline()`:

- **Ordinal:** `'body/3'` (the fourth block-level child of the body), `'body/3/1'` (a row, or a
  run), `'header:rId3/0'`. Stable until the content changes.
- **paraId:** `'w14:5A2B1C3D'` where Word wrote one; this package writes `w14:paraId` on
  paragraphs it creates when the document already uses them. Stable across edits.
- **Text:** `{ contains: 'Chapter 1' }`, first match, as the MCP servers' `near_text` tools.

```ts
await pkg.outline();
// { paragraphs: [{ address: 'body/0', paraId: '5A2B1C3D', style: 'Heading1', text: 'Chapter 1' }, ...],
//   tables: [{ address: 'body/4', rows: 3, cols: 2 }], headers: [...], footers: [...] }
pkg.body.paragraphAt('body/3').insertParagraph('New', 'After');
```

The MCP tool set of section 2 then maps onto one-liners: `add_paragraph` is
`body.insertParagraph(text, 'End')` plus `style`; `insert_line_or_paragraph_near_text` is
`body.search(text)[0].paragraphs[0].insertParagraph(line, 'After')`; `delete_paragraph(index)`
is `body.paragraphAt('body/3').delete()`; `get_document_outline` is `outline()`;
`search_and_replace` is `body.search(a).forEach(r => r.insertText(b, 'Replace'))`, which is
exactly the Office JS idiom. `docx4j-mcp` can grow in-place editing tools over this package
for the add-in and Node cases.

### 3.4 Compatibility with Office JS, enforced

A compile-time test (`test/office-js-subset.ts`, as the objects package's
`test/readme-examples.ts` does with Office JS stubs) declares the intended subset as
TypeScript interfaces copied from `@types/office-js` and checks that `Body`, `Paragraph`,
`Range`, `Table` and `Font` here are assignable to them, minus the `load` / `sync` / `context`
members and with `Promise<T>` where this package marshals. A function written as
`(body: OfficeSubset.Body) => ...` then type-checks against both. Where Office JS returns a
collection proxy (`ParagraphCollection`) this package returns an array; the subset types say
`ArrayLike<Paragraph> & { items: Paragraph[] }` so `.items` works on both sides.

### 3.5 Custom XML parts, XML mapping and typed content controls (WordApiDesktop 1.3)

WordApiDesktop 1.3 (August 2026) gives add-ins a native XML mapping model: `Word.XmlMapping`
on a content control (`setMapping(xpath)`, `setMappingByNode(node)`, `prefixMappings`,
`isMapped`, `customXmlPart`, `customXmlNode`, `delete()`), a `CustomXmlPart` /
`CustomXmlNode` model with XPath queries, node insertion and prefix mappings, and typed
content controls. That is docx4j's home ground (`w:dataBinding`, `CustomXmlDataStoragePart`,
OpenDoPE's `BindingHandler` and `XPathsPart`), so the same surface is offered here, over the
same tree. Building blocks and `Template` objects are out of scope.

```ts
// Word.CustomXmlPartCollection (subset): pkg.customXmlParts
pkg.customXmlParts.items                       // CustomXmlPart[], as pkg.customXmlDataStorageParts (CR-001) by itemId
pkg.customXmlParts.getByNamespace(ns)          // the parts whose document element is in that namespace
pkg.customXmlParts.getItem(id)                 // by itemId ('{...}', case-insensitive)
pkg.customXmlParts.add(xml)                    // new CustomXmlDataStoragePart + properties part with a fresh itemID, related from the main part

// Word.CustomXmlPart (subset), backed by CustomXmlDataStoragePart (a DOM) and its properties part
interface CustomXmlPart {
  readonly id: string;                         // itemId
  readonly namespaceUri: string;               // of the document element
  readonly builtIn: boolean;                   // core/extended/cover-page properties stores
  readonly documentElement: CustomXmlNode;
  readonly namespaceManager: CustomXmlPrefixMappingCollection;   // addNamespace(prefix, uri), lookupNamespace(prefix), lookupPrefix(uri), items
  readonly schemaCollection: string[];         // ds:schemaRef URIs from the properties part
  getXml(): string;
  setXml(xml: string): void;
  selectNodes(xpath: string, namespaceMappings?: string): CustomXmlNode[];   // 'xmlns:ns0=...' as Word's prefixMappings, or the manager's
  selectSingleNode(xpath: string, namespaceMappings?: string): CustomXmlNode | undefined;
  insertElement(xpath: string, xml: string, namespaceMappings?: string, index?: number): CustomXmlNode;
  updateElement(xpath: string, xml: string, namespaceMappings?: string): void;
  deleteElement(xpath: string, namespaceMappings?: string): void;
  insertAttribute(xpath: string, name: string, value: string, namespaceMappings?: string): void;
  updateAttribute(...); deleteAttribute(...);
  delete(): void;                              // removes the part, its properties part and the relationships; unlinks mappings
  readonly part: CustomXmlDataStoragePart;     // extension: the part
}

// Word.CustomXmlNode (subset), a view over a DOM node
interface CustomXmlNode {
  readonly baseName: string; readonly namespaceUri: string; readonly nodeType: 'Element' | 'Attribute' | 'Text' | ...;
  nodeValue: string; text: string; readonly xml: string; readonly xpath: string;   // xpath: the canonical /ns0:a[1]/ns0:b[2] form Word writes
  readonly attributes: CustomXmlNode[]; readonly childNodes: CustomXmlNode[]; readonly parentNode: CustomXmlNode | undefined;
  readonly firstChild: CustomXmlNode | undefined; readonly lastChild: ...; readonly nextSibling: ...; readonly previousSibling: ...;
  readonly ownerPart: CustomXmlPart;
  hasChildNodes(): boolean;
  selectNodes(xpath: string, namespaceMappings?: string): CustomXmlNode[];
  selectSingleNode(xpath: string, namespaceMappings?: string): CustomXmlNode | undefined;
  appendChildNode(xml: string): CustomXmlNode;   // or (name, namespaceUri, nodeType, nodeValue) as Office JS
  insertNodeBefore(xml: string, nextSibling: CustomXmlNode): CustomXmlNode;
  removeChild(child: CustomXmlNode): void;
  replaceChildNode(oldNode: CustomXmlNode, xml: string): CustomXmlNode;
  delete(): void;
  readonly node: Node;                          // extension: the DOM node
}

// Word.XmlMapping (subset): contentControl.xmlMapping, backed by w:dataBinding
interface XmlMapping {
  readonly isMapped: boolean;
  readonly xpath: string;                       // w:xpath
  readonly prefixMappings: string;              // w:prefixMappings, "xmlns:ns0='...' xmlns:ns1='...'"
  readonly customXmlPart: CustomXmlPart | undefined;      // by w:storeItemID
  readonly customXmlNode: CustomXmlNode | undefined;      // the XPath evaluated now
  setMapping(xpath: string, prefixMappings?: string, part?: CustomXmlPart): boolean;   // false when the XPath selects nothing, as Word
  setMappingByNode(node: CustomXmlNode): boolean;          // writes node.xpath and the node's prefixes
  delete(): void;                               // removes w:dataBinding
}

// Word.ContentControl (subset), typed by w:sdtPr: type is the kind Word reports
interface ContentControl {
  readonly type: 'RichText' | 'PlainText' | 'Picture' | 'DatePicker' | 'ComboBox' | 'DropDownList' | 'CheckBox' | 'RepeatingSection' | 'RepeatingSectionItem' | 'Group' | 'BuildingBlockGallery' | 'Citation' | 'Bibliography' | 'Equation';
  tag: string; title: string; id: number; text: string; placeholderText: string;
  appearance: 'BoundingBox' | 'Tags' | 'Hidden'; color: string; cannotDelete: boolean; cannotEdit: boolean; removeWhenEdited: boolean;
  readonly xmlMapping: XmlMapping;
  readonly paragraphs: Paragraph[]; readonly tables: Table[]; readonly contentControls: ContentControl[];
  // the kind-specific properties, undefined for the other kinds (Office JS: checkboxContentControl, ...)
  readonly checkboxContentControl?: { isChecked: boolean; checkedSymbol; uncheckedSymbol };
  readonly datePickerContentControl?: { dateFormat: string; dateDisplayLocale: string; dateCalendarType; dateStorageFormat };
  readonly dropDownListContentControl?: { listItems: { displayText: string; value: string }[]; addListItem(...); deleteAllListItems() };
  readonly comboBoxContentControl?: ...;
  readonly pictureContentControl?: { readonly inlinePicture: InlinePicture | undefined };
  readonly repeatingSectionContentControl?: { readonly items: ContentControl[]; allowInsertDeleteSection: boolean; sectionTitle: string; insertItemAfter(index)... };
  readonly groupContentControl?: {};
  insertText(text: string, location: 'Start' | 'End' | 'Replace'): Range;
  insertParagraph(...); insertOoxml(...); search(...); getRange(...); getOoxml(); delete(keepContent: boolean): void;
  readonly element: TypedNamedValue<SdtBlock | SdtRun | CTSdtRow | CTSdtCell>;   // extension
}
body.insertContentControl(kind?: ContentControl['type']): ContentControl        // wraps the body's content, as Office JS
paragraph.insertContentControl(kind?): ContentControl                           // wraps the paragraph
range.insertContentControl(kind?): ContentControl                               // wraps the run(s)
```

The model already types all of it: `CTDataBinding` (`xpath`, `prefixMappings`,
`storeItemID`), `SdtPr`'s union of kinds (`CTSdtText`, `CTSdtDate`, `CTSdtDropDownList`,
`CTSdtComboBox`, `SdtPr.Picture`, `SdtPr.Group`, `SdtPr.RichText`, `CTSdtDocPart`, w14
`CTSdtCheckbox`, w15 `CTSdtRepeatedSection`, `CTSdtAppearance`), and the custom XML part's
`DatastoreItem`. The views are a translation, not a new model. Two pieces of docx4j come with
them and are worth exposing under docx4j's names: `BindingHandler.applyBindings()` (push the
custom XML values into the bound controls, what Word does on open) and the reverse
`XmlDataStorage.updateFromControls()`; they are `pkg.customXmlParts.applyBindings()` and
`updateFromContentControls()` here, and are the Phase E of this CR because
OpenDoPE's repeats and conditions build on them.

### 3.6 XPath: how doable

Very. Custom XML parts are a DOM here already (CR-001 `CustomXmlDataStoragePart`), and XPath
1.0 over a DOM is a solved problem in both runtimes:

- **Browsers and Office add-ins:** `document.evaluate(expr, node, resolver, type)` is native,
  XPath 1.0 complete, and takes a namespace resolver built from the prefix mappings.
- **Node:** the `xpath` package (goto100, MIT, 0.0.34, 180 KB unpacked, no dependencies) is
  the standard companion of `@xmldom/xmldom`, the DOM the runtime uses in Node; `xpath.useNamespaces(map)`
  gives a selector with prefixes.

Measured on 2026-09-10 with the docx4j `OpenDoPE/invoice.docx` fixture, through this
package: the three `w:dataBinding` XPaths of the document (`/invoice[1]/customer[1]/name[1]`
and two `items/item[1]/...` paths) each select their node from the custom XML DOM, with the
prefix map parsed from `w:prefixMappings`, in 4.2 ms for the three including the part parse;
`count(//*)` and `name(/*)` work too. Word's own binding XPaths are simple location paths with
positional predicates, well inside XPath 1.0.

Design: an `XPathEngine` interface with one method,
`select(expr: string, context: Node, namespaces: Record<string, string>): Node[]` (plus
`selectValue` for string, number and boolean results). The default engine uses
`document.evaluate` when it exists and otherwise `import('xpath')`; `xpath` is an **optional
peer dependency** so add-in bundles do not carry it, and `pkg.xpathEngine` can be set to
anything else (a consumer with a different DOM, or one who wants no dynamic import). The
canonical `xpath` a `CustomXmlNode` reports is computed here (walk to the root counting
same-name siblings), which is what `setMappingByNode` and Word's `XmlMapping.xpath` write.

XPath over the **WordprocessingML tree** (the typed objects, not a DOM) is a different
matter and not proposed: docx4j does it by marshalling to a DOM and mapping nodes back through
a JAXB `Binder`, which this runtime does not have. The typed tree has `walk` / `find` (3.2) and
`PARENT`, and the agent surface has addresses; that covers the uses. If demand appears, the
route is a DOM view over the typed tree, its own CR.

### 3.7 Change tracking and find-and-replace (phase F; requested by CR-003 section 4.2)

Office JS has `document.changeTrackingMode` (`Off` | `TrackAll` | `TrackMineOnly`),
`Word.TrackedChange` (`type`: `Added` | `Deleted` | `Formatted` | `None`; `author`, `date`,
`text`; `accept()`, `reject()`, `getRange()`) and `getTrackedChanges()` on body, paragraph
and range. The same here:

- `pkg.changeTrackingMode`, with `trackedChangeAuthor` and an optional fixed date (the
  package's, since there is no signed-in user). When on, every mutation of the content API
  writes Word's revision markup instead of editing in place: `insertText` wraps the new
  run(s) in `w:ins`; a deletion moves the runs into `w:del` with `w:t` turned into
  `w:delText`; a replacement is a `w:del` followed by a `w:ins`; `insertParagraph` marks the
  new paragraph mark inserted (`w:pPr/w:rPr/w:ins`) and `delete()` marks it deleted;
  `Font` and paragraph property writes keep the old properties in `w:rPrChange` /
  `w:pPrChange`; row insertions and deletions go on `w:trPr`. Ids come from a per-package
  counter above the highest in use; author and date from the settings.
- The text model already reads the accepted view (`w:del` excluded, `w:ins` included), so
  `text`, `search` and addresses see the document as it will be once accepted, which is
  what a reviewer and an agent want; a `{ view: 'original' }` option on `text` and `search`
  gives the other view when needed.
- `TrackedChange` views over `w:ins`, `w:del`, `w:rPrChange`, `w:pPrChange` and the
  paragraph-mark and row forms: `accept()` unwraps or removes, `reject()` restores;
  `getTrackedChanges()` on `Body`, `Paragraph` and `Range`, and `acceptAll()` /
  `rejectAll()` on `Body` (docx4j's accept-all in the Java `docx4j-mcp` is the
  reference). The editor renders and lists them (CR-003 section 4.2).
- `replaceText(find, replace, options?)` on `Body`, `Paragraph` and `Range`: `search`, then
  `insertText(replace, 'Replace')` on each match from last to first, so offsets stay valid;
  returns the count. Tracked when the mode is on. This is the verb agents and the UI's
  Find and Replace call; the Office JS idiom remains available.

### 3.8 Comments (phase G; requested by CR-003 section 3.3)

Office JS has `Word.Comment` (`authorName`, `authorEmail`, `content`, `creationDate`,
`resolved`, `replies`, `reply(text)`, `delete()`, `getRange()`), `Range.insertComment(text)`
and `getComments()` on body, paragraph and range. The same here, over the four parts a
current Word writes, all typed and loaded by CR-001 already:

- `w:comments` (`CommentsPart`): the comment's id, author, initials, date and its content
  paragraphs (the first opening with a `w:annotationRef` run in `CommentReference` style).
- `w:commentRangeStart` / `End` in the body around the commented range, and a run holding
  `w:commentReference` after it.
- `w:commentsExtended` (`CommentsExtendedPart`, w15): per comment, keyed by the
  `w14:paraId` of its first paragraph, the `w15:done` flag and `w15:paraIdParent` for a
  reply, which is how threads are formed.
- `w:commentsIds` (w16cid `durableId`) and `w:people` (authors' presence data), and, when
  present, `w:commentsExtensible` (w16cex, a UTC date), kept in step.

Operations: `getComments()` returns `Comment` views in document order, replies nested under
their parent; `content` reads the comment's text (the same text model), and setting it
replaces the paragraphs; `resolved` reads and writes `w15:done`; `reply(text)` adds a
comment with the same range whose first paragraph's `paraId` is linked by `paraIdParent`;
`delete()` removes the comment, its replies, the range markers, the reference run and the
entries in the three side parts; `Range.insertComment(text)` allocates the next id and
`paraId`, writes the markers and reference run, the comment with one paragraph in
`CommentText` style, and the side-part entries, creating any of the four parts that are
absent (with their relationships and content types, through `addTargetPart`). Author,
initials and email come from package-level settings, the same as `trackedChangeAuthor`; an
agent's comments carry its name. A comment's range may span paragraphs; `getRange()`
returns a `Range` per paragraph it touches (extension: Office JS returns one range).

### 3.9 Lists (phase H; requested by CR-003 section 3.4)

Office JS has `Word.List` (`id`, `levelTypes`, `levelExists`, `getLevelParagraphs`,
`setLevelNumbering`, `setLevelBullet`, `setLevelIndents`), `Word.ListItem` (`level`,
`listString`, `siblingIndex`), and on `Paragraph`: `isListItem`, `list`, `listItem`,
`startNewList()`, `attachToList(listId, level)`, `detachFromList()`. The same here over
`w:numPr` and the numbering part:

- `List` is a view over a `w:num` and the `w:abstractNum` it points to (through
  `NumberingDefinitionsPart`), `id` being the `w:numId`; `levelTypes` reads each level's
  `w:numFmt` as `Bullet` or `Number` (Office JS's two kinds); `setLevelNumbering` /
  `setLevelBullet` / `setLevelIndents` write the level's `w:numFmt`, `w:lvlText`, `w:start`
  and `w:ind`, copying the abstract definition first when other `w:num`s share it, so a
  change stays local to this list.
- `Paragraph.startNewList()` creates a `w:abstractNum` from docx4j's default definitions
  (`NumberingDefinitionsPart.unmarshalDefaultNumbering`: a bullet set and a decimal set;
  the resource is embedded here as `DEFAULT_STYLES_XML` is) and a `w:num` for it, adds the
  numbering part and its relationship when the document has none, and sets the paragraph's
  `w:numPr`; `attachToList(listId, level)` sets `w:numPr`; `detachFromList()` removes it;
  `listItem.level` reads and writes `w:ilvl`. A restart is a new `w:num` on the same
  abstract definition with a `w:lvlOverride` / `w:startOverride` for level 0.
- `listItem.listString` (the rendered label) and `siblingIndex` need CR-001 Phase B's
  `Emulator`. **Phase B landed on 2026-09-19** (`Emulator`, `NumberingState`, `NumberingStates`,
  `pkg.getNumberingEmulator()`), so phase H is unblocked: `listString` is the label
  `emulator.getNumber(p.pPr, state)` answers, counted in the state of the paragraph's story,
  and the editor's list rendering (CR-003 section 3.4) no longer waits.
- A paragraph whose style carries `w:numPr` (a "List Number" style) is a list item through
  the style; `isListItem` is true and `list` resolves through the style's `w:numPr` (Phase
  B's `PropertyResolver` gives the effective `numPr`; before it, the direct one only).

### 3.10 The `Word` shim and the source generators (phase I; requested by CR-003 section 3.5)

Section 3.4 promises that the content API is a structural subset of `Word.*`. Phase I
makes that executable: a `Word` object (`@docx4j/core-ts/office-js`) whose `Word.run(fn)`
calls `fn` with a `context` over a package (`Word.run(pkg, fn)` here, since there is no
host document), where:

- `context.document.body` is the package's `Body`; `context.document.getSelection()` is a
  `Range` the caller supplies (the editor's selection; none in Node); `context.document.
  changeTrackingMode`, `properties` (core properties through `DocPropsCorePart`),
  `getComments()`.
- `load(...)` on any object is a no-op returning the object; `context.sync()` resolves the
  pending results: `getOoxml()` and other asynchronous calls return `ClientResult`-shaped
  objects whose `value` is filled when `sync()` resolves, as in Office JS.
- Collections are arrays with an `items` property (the subset types already say
  `ArrayLike & { items }`); `getFirst()`, `getFirstOrNullObject()` (with `isNullObject`)
  are provided since add-in code uses them constantly.
- The enums are objects of the string values the API accepts: `Word.InsertLocation`,
  `Word.Alignment`, `Word.UnderlineType`, `Word.ChangeTrackingMode`, `Word.BreakType`,
  `Word.ContentControlType`, `Word.SearchOptions` shape.
- Every object handed out is a proxy: a member that the subset does not implement throws
  `NotSupportedError` naming the member, so an add-in's unsupported call fails at the call
  with a clear message rather than silently. A `Word.supported` set lists the implemented
  members, generated from the subset declarations, for tools that want to check a script
  before running it (CR-003's console).

Use in Node: run an add-in's `Word.run` callbacks against a package in a test, with the
saved docx as the assertion; this is a way to test add-in logic in CI without Word.

Two generators, for reveal codes and for agents learning the API from examples:

- `toSource(element)` in the objects package's `builders/wml` (its next CR): the factory
  call that builds the element.
- `toApiScript(element | Paragraph | Range)` here: the content-API calls that produce it
  where verbs exist (`insertParagraph`, `style`, `font`, `insertTable`, `insertContentControl`,
  ...), falling back to `insertXml` with the marshalled fragment for the rest; emitted as
  TypeScript against `body`.

### 3.11 Scripts and directionality (foundations; CR-003 section 3.7)

The content API targets left-to-right text first and must not assume it. Commitments,
with what phases B and D already do and what is still to be done:

- Offsets in `Range`, `search`, addresses and `TextSegment` are UTF-16 code units, as in
  Office JS; the split in `Paragraph.splitAt` must never fall inside a surrogate pair or
  a grapheme cluster: **to do**, `Intl.Segmenter` (grapheme) to move the split to the
  cluster boundary, with a test on an emoji sequence and on Devanagari.
- `matchWholeWord` uses `(?<![\w])...(?![\w])`, which is ASCII-minded: **to do**,
  `Intl.Segmenter` word boundaries when available (all current browsers and Node 16+),
  the regex as the fallback; `matchCase: false` uses the `i` flag, which is Unicode
  case-insensitive under the `u` flag: **to do**, add `u`.
- The run mapping writes `w:bCs`, `w:iCs` and `w:szCs` with their Latin twins (done), so
  complex-script text is formatted by the same calls; `Font` gains `nameBidi`,
  `nameEastAsia` and `sizeBidi` (WordApiDesktop) with Phase B's font work: **later**.
- `Paragraph.alignment` maps `start`/`end` as well as `left`/`right` (done); the indent
  properties read `w:ind/@w:left` and `@w:right` and should also read the strict-form
  `@w:start` and `@w:end` and write whichever the paragraph already uses: **to do**.
- A `bidi` property on `Paragraph` (`w:bidi`) and `rtl` on `Font` (`w:rtl`), so the editor
  can set direction without the tree: **to do**, small.
- Nothing in the text model depends on direction: `w:bidi` and `w:rtl` are display, and
  the logical order of runs is the document order, which is what the model keeps.

### 3.12 What stays as it is

- `contents` remains the typed tree and `content` arrays remain plain arrays. Nothing is
  wrapped in proxies; `Paragraph` and friends are light views holding a reference to the
  element and its container, created on access and cheap to discard. A user who pushes to
  `body.content` directly keeps working (with the `deepCopy` idiom for `PARENT`).
- The packaging layer keeps docx4j's names; only the content API takes Office JS's. Where
  Office JS has no name (the tree, addresses, `insertXml`, `outline`), the extension is marked
  as such in the doc comment.
- Everything mutates the tree in place, marks the part for re-marshalling (CR-001's rule), and
  links `PARENT`. Inserts reject an element the container cannot hold, naming what was passed:
  the guard an agent needs so that a wrong tree fails at insert time, not in Word.

## 4. Where each piece lives

| Piece | Package | Why |
|---|---|---|
| `wml` fragments, constructors, `textOf`, `walk`, `find` | objects (`builders/wml`, its CR-002) | tree only; add-ins that never load a package want them |
| generated element wrappers and creators (docx4j `ObjectFactory` names: `createRT`, `createPElement`, `createP`; `el.p`) | compiler CR-010 (done); objects package ships `factory/*` and `el/*` | mechanical, complete, one source for QNames |
| `Body`, `Paragraph`, `Range`, `Table`, `Font`, `ContentControl` views; docx4j aliases; `insertOoxml` / `insertXml` | this package (`src/model/content/`) | needs parts (image parts and relationships, headers and footers by relationship) |
| addresses, `outline()`, `paragraphAt` | this package | needs the package (headers, footers, footnotes) |
| `CustomXmlPart`, `CustomXmlNode`, `XmlMapping`, typed `ContentControl`, `XPathEngine` (native `evaluate` or the optional `xpath` package) | this package (`src/model/customxml/`) | needs parts (the custom XML part, its properties part, `storeItemID`) |
| the Office JS subset types and the assignability test | this package (`test/office-js-subset.ts`) | the compatibility promise lives with the implementation |
| MCP tools over the above | `docx4j-mcp` (or a new `docx4j-mcp-ts`) | product, not library |

## 5. Phasing

| Phase | Content | Effort |
|---|---|---|
| A | objects `builders/wml`: `wml` template with the declarations, `p`/`r`/`t`/`tbl`, `textOf`, `walk`, `find`; tests against marshalled XML | 2 days |
| B | `Body` and `Paragraph` with `insertParagraph`, `insertText`, `text`, `style`, `font`, `search` (within runs), `delete`, `getOoxml`, `insertXml`; `Range` over runs; the Office JS subset test; README rewritten around `pkg.body` | 4 days |
| C | `Table`, `TableCell`, `insertTable`, `insertInlinePictureFromBase64` (ImagePart + relationship + `wp:inline`), `insertOoxml` from a `pkg:package`, `ContentControl` | 4 days |
| D | addresses (ordinal, paraId, text), `outline()`, `paragraphAt`; a note in `docx4j-mcp`'s CR | 2 days |
| E | `CustomXmlPart` / `CustomXmlNode` with the `XPathEngine`, `XmlMapping`, typed `ContentControl` properties, `insertContentControl`; `applyBindings` / `updateFromContentControls` (docx4j `BindingHandler`) | 5 days |
| I | The `Word` shim (3.10): `Word.run(pkg, fn)`, `load` / `sync`, collections with `items`, enums, proxies throwing `NotSupportedError`, `Word.supported`; `toApiScript`; usable in Node to test add-in code against a package | 4 days |
| H | Lists (3.9): `List` and `ListItem` views, `startNewList` from docx4j's default definitions, `attachToList`, `detachFromList`, level, restart; labels from Phase B | 4 days |
| G | Comments (3.8): `getComments()`, `Comment` views with `content`, `resolved`, `reply`, `delete`, `getRange`; `Range.insertComment`; the four comment parts created and kept in step | 4 days |
| F | Change tracking (3.7): `changeTrackingMode` in Office JS's shape, every mutation writing `w:ins` / `w:del` / `w:rPrChange` / `w:pPrChange` / row revisions when on, `TrackedChange` views with `accept` / `reject`, `getTrackedChanges()`; `replaceText(find, replace, options)` as a verb, tracked or not; the text model's accepted view already excludes `w:del` | 5 days |

## 6. Open questions

1. How far to take the Office JS surface. Recommendation: the members listed in 3.1, which
   are the ones add-in code uses for content; not `load`, `track`, `select`, `getComments`,
   fields or the collection proxies. Add members on demand, keeping assignability.
2. Units. Office JS reports indents and spacing in points; the tree holds twips and
   half-points. Recommendation: points on the views, as Office JS, converted on read and write;
   the tree stays as it is.
3. `search` across runs (Word splits words across runs freely). Recommendation: within runs in
   Phase B; cross-run matching with run splitting and merging in its own CR, shared with the
   Java implementation's approach.
4. Ordinal addresses count block-level children of the body (paragraphs, tables, sdt blocks,
   altChunks) or paragraphs only? Recommendation: block-level children, so a table is
   addressable; `outline()` lists both so the agent never counts.
5. Whether `insertOoxml` with a `pkg:package` merges styles and numbering from the incoming
   package or only its content. Recommendation: content plus the parts the content references
   (images, embedded objects) in this CR; style merging is what docx4j's MergeDocx does and is
   a separate product. *Reopened 2026-11-11 by the editor's ED-005 proposal 46: Word 365 resolves a Flat OPC chunk by a
   simple rule (CR-005 section 11.1), not MergeDocx's, and CR-005 section 11's `importFlatOpc` implements it. Jason, 2026-11-11:
   Word's own `insertOoxml` is measured first through the portfolio's Word bridge, and its rule becomes the default. Done
   2026-11-11, CR-005 section 11.6: Word's `insertOoxml` reconciles by the same rule, and so does this package's now.*
6. Tagged template versus function for `wml`. Recommendation: both, the template calling the
   function; the template can interpolate typed values in place.
7. Whether `xpath` should be an optional peer dependency (dynamic import when there is no
   native `document.evaluate`) or a hard dependency. Recommendation: optional peer; Node users
   install it once, add-in bundles never see it, and `pkg.xpathEngine` stays pluggable.
8. `CustomXmlNode.xml` / `appendChildNode(xml)` accept XML text, as Word does, but Office JS's
   `appendChildNode(name, namespaceUri, nodeType, nodeValue)` form also exists. Recommendation:
   both signatures, since the text form is what agents produce.

## 7. Implementation notes: phases B and D (2026-09-10)

`src/model/content/` (`Body`, `Paragraph`, `Range`, `Font`, `search`, `fragments`, `tree`),
exported from `.` and `./model`; `MainDocumentPart.body` / `getBody()`, the same on
`HeaderPart` and `FooterPart` (address prefixes `header:<relId>`, `footer:<relId>`);
`WordprocessingMLPackage.body`, `getBody()`, `outline()`, `paragraphAt()`. Seven tests in
`test/content.test.mjs`; `test/office-js-subset.ts` is the assignability check of section 3.4
(compiled by `npm run typecheck`). The README's Hello World is now
`pkg.body.insertParagraph('Hello World', 'End')`.

What is in: `Body` `paragraphs` (descending into tables and content controls), `text`,
`insertParagraph`, `insertText`, `insertBreak`, `insertElement` (validated against the Body
content union, PARENT linked), `insertXml`, `search`, `clear`, addresses (`elementAt`,
`paragraphAt`, `addressOf`, `outline`), the docx4j aliases; `Paragraph` `text` (get and set),
`style`, `styleBuiltIn`, `alignment`, the indents and spacing in points, `outlineLevel`,
`font`, `paraId`, `runs`, `insertText`, `insertParagraph`, `insertBreak`, `search`,
`getRange`, `delete`; `Range` `text`, `font` (runs split at the boundaries), `insertText`
(a replacement keeps the formatting of the first replaced character, as Word), `delete`,
`search`; `Font` bold, italic, underline, strike, sub/superscript, name, size, color,
highlightColor; search with `matchCase`, `matchWholeWord`, `matchWildcards`, matching
**across runs** (question 3 turned out cheap: matches are found on the paragraph's text and
mapped back to segments; only formatting needs the split). New paragraphs get a `w14:paraId`
when the document already uses them.

Departures and deferrals, all deliberate:

- `getOoxml()` is not offered; `getXml()` returns the part's or paragraph's XML. Wrapping a
  fragment in a `pkg:package` with the styles it needs is Phase C's `insertOoxml` work.
- `Font` reads report direct formatting of the first run in scope (Office JS reports effective
  formatting); CR-001 Phase B supplies the resolver. `Paragraph.font` is over the runs, not the
  paragraph mark. `alignment` is `'Unknown'` when `w:jc` is absent, for the same reason.
- `Body.tables` returns elements; `Table` views are Phase C. `insertXml` returns the inserted
  views (paragraphs, or `{ element, container }`), not a `Range`, since a fragment may hold
  several blocks.
- `styleBuiltIn` mapped ids to names by inserting spaces (`Heading1` to `Heading 1`), and `style`
  was the id. **Corrected 2026-09-16** to Office JS's meaning (section 11): `style` is the display
  name, `styleBuiltIn` the `Word.Style` value or `'Other'`, and the id is the `styleId` extension.
- `outlineLevel` is `w:outlineLvl + 1`, 10 when absent.
- Phase A landed in the objects package on 2026-09-10 (its CR-002, `builders/wml`), and the
  private copies here were replaced by imports the same day: `fragments.mts` and
  `runOptions.mts` are gone; `tree.mts` keeps only the paragraph text model (`segmentsOf`,
  `runsOf`, `runItemsOf`, `childrenOf`, `BLOCK_LEVEL_TYPES`, `runOf`, `paragraphOf`) and
  re-exports `walk`, `find`, `linkParents`, `textOf`, `isElement`, `typeNameOf`. `Font` goes
  through the builders' `applyRunOptions` / `readRunOptions`; `Body.insertXml` calls the
  builders' `wml` with `{ wrapper: 'body', preprocess }`. The `./model` subpath re-exports the
  builders so that one import serves the content API and the tree.
- A finding from that move: the model keeps the runs of `w:ins`, `w:del`, `w:moveFrom` and
  `w:moveTo` under docx4j's property name `customXmlOrSmartTagOrSdt`, not `content`. The text
  model here read `content` and silently dropped text inside tracked insertions; `runItemsOf`
  now reads by the model's names, and a test covers search and formatting inside a `w:ins`
  and the exclusion of `w:del`.

## 8. Implementation notes: phase C (2026-09-15)

`src/model/content/` gains `Table.mts` (`Table`, `TableRow`, `TableCell`, `cellOf`),
`InlinePicture.mts` (the view, the image header readers, `addImage`, `drawingFor`) and
`ContentControl.mts`, with `ooxml.mts` holding the `insertOoxml` machinery that `insertXml`
now shares; all are exported from `.` and `./model`. Nine tests in `test/content-c.test.mjs`
(`test/content.test.mjs` untouched), one new fixture, and `test/office-js-subset.ts` extended
with `Table`, `TableRow`, `TableCell`, `InlinePicture` and `ContentControl`.

What is in:

- **Tables.** `Body.tables` now returns `Table` views (it returned elements in phase B);
  `Body.insertTable(rowCount, columnCount, location, values?)` over the objects package's `tbl`
  builder, with the grid sized to the section's text width. `Table`: `rowCount`, `rows`,
  `values` (get and set), `style`, `styleBuiltIn`, `headerRowCount`, `getCell`, `addRows`,
  `deleteRows`, `delete`, `element`, plus `columnWidths()`, `text` and `parentTableCell`.
  `TableRow`: `rowIndex`, `cellCount`, `cells`, `values`, `isHeader`, `insertRows`, `delete`.
  `TableCell`: `body` (a `Body` over the `w:tc`), `paragraphs`, `tables`, `text`, `value`,
  `insertParagraph`, `insertText`, `rowIndex`, `cellIndex`, `parentRow`, `parentTable`,
  `width` / `columnWidth`. `Paragraph.parentTableCell` is section 3.1's.
- **Pictures.** `Body.insertInlinePictureFromBase64(base64, location, options?)` and the same on
  `Paragraph` (with `'Replace'`): an `ImagePart` under `/word/media/imageN.<ext>`, a
  relationship from the part the body belongs to (the main document part, or the header or
  footer), and a `w:drawing`/`wp:inline` built exactly as docx4j's
  `BinaryPartAbstractImage.createImageInline` writes it. `imageInfoOf` reads PNG (IHDR and
  pHYs), JPEG (SOFn and the JFIF APP0 densities), GIF and BMP headers, which is what docx4j
  gets from XML Graphics Commons' `ImageInfo`, with the same 96 dpi default; EMU is
  `px / dpi * 914400`, and an image wider than the text area is scaled down as docx4j's
  `CxCy.scale` does. `InlinePicture` has `width`, `height` (points), `altTextDescription`,
  `altTextTitle`, `imageFormat`, `getBase64()` (and Office JS's name `getBase64ImageSrc()`),
  `delete()`, `paragraph`, plus `relId`, `inline` and `imagePart()`. `Body.inlinePictures` and
  `Paragraph.inlinePictures` are Office JS collections that phase C needed for its own tests.
- **`insertOoxml`** on `Body`, `Paragraph` and `Range`. A flat OPC `pkg:package` is loaded with
  CR-001's container, its body content taken, and every part that content references through
  relationships copied into the target package under a free name with a fresh relationship id;
  the `r:embed` / `r:id` / `r:link` references in the content are rewritten. A bare `w:p` /
  `w:tbl` fragment is accepted as well, which is what `insertXml` takes: both go through
  `contentOf()`.
- **Content controls.** `ContentControl` over `w:sdt` in all four forms, with `form`, `type`,
  `tag`, `title`, `id`, `text`, `paragraphs`, `tables`, `contentControls`, `insertText`,
  `insertParagraph`, `search`, `getRange`, `delete(keepContent)`, `getXml` and `element`;
  `Body.contentControls` and `Paragraph.contentControls` in document order, nested ones
  included. `insertContentControl`, the typed kinds and `w:dataBinding` stay phase E.

Departures and deferrals, all deliberate:

- `insertOoxml` returns the inserted views, as `insertXml` does, not the single `Range` of
  section 3.1: a package may bring several blocks (section 7 recorded the same for `insertXml`).
  At paragraph and range level, a fragment of exactly one `w:p` has its runs merged into the
  paragraph at `'Start'` / `'End'` (range: `'Before'` / `'After'` / `'Replace'`), which is what
  Word's paste does; anything else is inserted as blocks before or after the paragraph.
- `insertInlinePictureFromBase64` is **synchronous**, as Office JS's is: the `wp:inline` is
  built from the generated factories (`factory/org_docx4j_dml`, `.../dml_picture`,
  `.../dml_wordprocessingDrawing`, `el.drawing`, `el.pic`) rather than parsed from the XML
  template docx4j uses, so nothing has to await the Jsonix context.
- `InlinePicture.altTextTitle` reads and writes `wp:docPr/@title`. Until objects 0.1.3 the
  model had no `title` on `CTNonVisualDrawingProps` (ECMA-376 1st edition) and the attribute was
  not marshalled; closed 2026-09-16 (section 14).
- Styles and numbering are not merged by `insertOoxml` (open question 5, as recommended):
  incoming content keeps its `w:pStyle` and `w:numPr` values, which resolve against the target's
  styles, or dangle. Style merging is what docx4j's MergeDocx does and stays out of scope.
- A copied part is carried as bytes (`ImagePart` for `image/*`, else `BinaryPart`), and its own
  relationships are copied recursively **keeping their ids**, so nothing inside a copied part
  (a chart's `c:chart`, say) has to be rewritten; only the inserted content's references change.
  Part names follow docx4j's `getNewPartName`: `/word/media/imageN.<ext>`, N free for that
  extension, so a package can hold `image1.gif` and `image1.png`, as docx4j's does.
- References are rewritten by attribute name (`embed`, `link`, `id`, `href`, the diagram and
  chart ones) **and** only when the incoming package really has a relationship of that id, so
  numeric ids (`w:bookmarkStart/@w:id`, `wp:docPr/@id`) are never touched. The walker is local
  (`visitReferences`) rather than the objects package's `walk` because it must also enter the
  DOM nodes an `xs:any` property may hold (an SVG twin's `r:embed` in a `a:extLst`).
- `Table.rows` and `TableRow.cells` descend into row- and cell-level content controls (an
  OpenDoPE repeat wraps its `w:tr` in a `w:sdt`), so `rows` is what Word shows. `addRows` puts
  new rows in the table's own content, never inside a repeat.
- `headerRowCount` counts **leading** rows carrying `w:tblHeader`, as Word's own property does;
  a `w:tblHeader` on a later row is left alone by the getter and cleared by the setter.
- `Table.style`, `styleBuiltIn` and `styleId` follow `Paragraph`'s (corrected 2026-09-16, section
  11); `insertTable` sets no style, so a new table is borderless until `styleBuiltIn = 'TableGrid'`
  (the default styles part has that style).
- `ContentControl.getRange()` is exact for a run-level control (the offsets its runs cover) and
  is the first paragraph's range for the block, row and cell forms, because a `Range` here is
  within one paragraph (section 7). `type` is `RichText` when `w:sdtPr` names no kind, as Word
  reports it; `w:text` is `PlainText`. `form` falls back to what the content holds, since
  objects CR-002 notes that a run-level `w:sdt` parsed at body level comes back as `SdtBlock`.
  `appearance`, `color`, `cannotDelete`, `placeholderText` and the kind-specific properties are
  phase E, along with `insertContentControl`. A row- or cell-level control refuses
  `insertParagraph` at `'Start'` / `'End'` and `insertText(..., 'Replace')`, naming what it
  holds, rather than putting a `w:p` next to a `w:tr`.
- Three extensions to phase B's code, all additive: `Body.sub(container, prefix)` (a view over a
  nested container: how a cell and a block content control get a body), `Body.paragraphFor(p)`
  (the view of a `w:p` reached through PARENT), and `Body.elementAt` accepting a prefix that
  itself holds slashes, so a cell's body is addressed `body/4/0/1` and its paragraphs
  `body/4/0/1/0`, which is what `outline()` already emits.
- A bug fixed on the way: `childrenOf` answered `sdtContent` for `SdtBlock` only, so paragraphs
  inside a row- or cell-level control (an OpenDoPE repeat) were invisible to `Body.paragraphs`,
  and `addressOf` gave up inside one. `childrenOf` now answers for every `w:sdt` kind, `pathOf`
  skips all four `SdtContent*` levels, and `rowsOf` / `cellsOf` / `SDT_TYPES` / `Located` are
  the shared traversal (`tree.mts`).
- `ooxml.mts` imports `packages/WordprocessingMLPackage.mjs` **dynamically** inside the
  function: `parts/wml` builds `Body` views, so a static import back would be the runtime cycle
  CLAUDE.md forbids. `insertOoxml` is asynchronous anyway.

Gaps found in the objects package (candidates for its own CRs, worked around here):

1. **No `wp:docPr/@title`** (closed in objects 0.1.3, section 14). `CTNonVisualDrawingProps`
   had `descr` but no `title`, so `altTextTitle` could not round trip.
2. **No drawing or inline-picture constructor in `builders/wml`** (closed in objects 0.1.4,
   section 15: `inlinePicture(relId, options)`). `drawingFor()` here was the
   counterpart of docx4j's `createImageInline` and needs only the tree (the relationship id is
   a string), so it belongs in the objects package next to `p`, `r` and `tbl`. It is written
   over the generated factories, so moving it is a copy.
3. **No row or cell builder** (closed in objects 0.1.4, section 15: `tr` and `tc`). `tbl(rows)`
   builds a whole table; `addRows` and `insertRows`
   need one row of the table's widths, so `rowElement()` here called `el.tr` / `el.tc` directly.
   `tr(cells, opts)` and `tc(blocks, opts)` in `builders/wml` would cover it.
4. `walk` does not enter DOM nodes held by `xs:any` properties (closed in objects 0.1.4,
   section 15: `walkAll`). That is the documented
   behaviour, not a defect, but anything that rewrites references has to know; a `walkAll` (or
   an option) in the objects package would save the copy here.

## 9. Implementation notes: phase G (2026-09-15)

Comments, as section 3.8 specifies them. `src/model/content/Comment.mts` (the `Comment` view),
`src/model/content/comments.mts` (the seam: the author identity, the marker traversal, the id and
date helpers, and the two registries below) and `src/parts/wml/comments.mts` (the part half:
loading and creating the four parts, the w16cex DOM, the two styles). `Body.getComments()`,
`Paragraph.getComments()` / `insertComment()`, `Range.getComments()` / `insertComment()`,
`WordprocessingMLPackage.author`. Eight tests in `test/comments.test.mjs`; `test/office-js-subset.ts`
gains a `Comment` interface and the three `getComments` / two `insertComment` members, and
`test/README.md` a manual Word check (6) and the `comments-two.docx` fixture.

What is in: reading a document Word wrote (author, initials, email from `w:people`, date,
content, `resolved` from `w15:done`, threads from `w15:paraIdParent`, the commented range as a
`Range` per paragraph); `insertComment` on a range or a paragraph, which splits the runs at the
boundaries, writes `w:commentRangeStart` / `End` and the reference run in the `CommentReference`
style, the comment with its paragraphs in `CommentText` style opened by a `w:annotationRef` run
and a fresh `w14:paraId`, and the `w15:commentsEx`, `w16cid:commentsIds`, `w:people` and (when
present) `w16cex` entries; creating any of the four parts that is absent, with its relationship
and content type through `addTargetPart`, and adding the two styles to the styles part;
`reply` (a new comment whose markers nest inside its parent's, linked by `paraIdParent`);
`resolved` as a read/write property; `delete()`, which removes the comment, its replies, every
marker, the reference runs and every side-part entry; `content` get and set; `getComments()` on a
body, a paragraph or a range, in document order with replies nested under their parent.

Departures and deferrals, all deliberate:

- **Asynchronous where Office JS is synchronous.** `getComments`, `insertComment`, `reply` and
  `delete` return promises, because they unmarshal (or create) the comment parts; section 3's
  rule is "only what marshals or unmarshals is asynchronous", and this is that. `resolved`,
  `content`, `replies` and `getRange()` are plain, since by then the parts are loaded.
- **One `Comment` type for comments and replies.** Office JS has `CommentReply` with a subset of
  `Comment`'s members; here a reply is a `Comment` (it is one in the file), `reply()` returns a
  `Comment` and `replies` is `Comment[]`. `parent` is an extension.
- **`id` is the OOXML `w:id`, a number**, not Office JS's opaque string, because that is what
  docx4j users and the markers work with. `paraId` (the w15/w16cid key), `initials`,
  `paragraphs`, `commentBody` (a `Body` over the comment's own content) and `element` (the
  `w:comment`; the model holds comments as values, not `{ name, value }` pairs) are extensions.
- **`creationDate` is `Date | undefined`** (Office JS always has one); a comment without `w:date`
  is legal and `comments-two.docx`-style documents exist.
- `getRange()` returns a `Range` per paragraph, as section 3.8 allows. A comment whose markers
  sit at block level (a range spanning whole tables) gets no range: only markers inside a
  paragraph are mapped to offsets. An empty range gets a reference run only, which is all Word
  requires (docx4j's `CommentsSample` says the same).
- **Reads unmarshal three parts, writes five.** `getComments()` unmarshals `w:comments`,
  `w15:commentsEx` and `w:people`, which is what the views read; `w16cid` and `w16cex` are only
  touched when a comment is inserted, replied to or deleted. A document whose comments are not
  read keeps all five byte for byte (a test). The styles part is only unmarshalled when its XML
  does not already name both comment styles, so a document that has them keeps it byte for byte.
- **No `w16cex` part is created**, only kept in step when the document has one. It was edited
  as a DOM until objects 0.1.3 typed it; now `CommentsExtensiblePart` (section 14).
- Comment **reactions** (`cr:`, Word 2020) and the `w16cid` "comments ids" of *replies to
  replies* beyond what Word writes are out of scope, as are comments on headers and footers
  (the API accepts them, but Word does not write them).
- The author identity is `WordprocessingMLPackage.author: { name, initials?, email? }`, default
  `{ name: 'docx4j' }`, read by the parts layer without importing the package (a structural
  read, to keep the import graph acyclic). Phase F's tracked changes use the same setting;
  `trackedChangeAuthor` in 3.7 should become `author` when it lands.
- **Two registries keep the import graph one-directional** (CR-001's "no runtime import cycles"):
  `setCommentPartsAccess` (the parts layer registers how to load and create the comment parts) and
  `setCommentApi` (`Comment.mts` registers the two entry points `Body`, `Paragraph` and `Range`
  call). `WordprocessingMLPackage` imports `src/parts/wml/comments.mts` for its registration, as
  `packages/index.mts` imports the package classes for theirs.

Objects-package gaps found (candidates for a CR there; none blocked this phase):

All three closed in objects 0.1.3 (2026-09-16, section 14):

1. **No `org_docx4j_w16cex` module.** `w16cex:commentsExtensible` was not generated, so the part
   loaded as a `DefaultXmlPart` and phase G edited its DOM. Now typed; `CommentsExtensiblePart`.
2. **`mc:Ignorable` was missing from `w:comments`**, `CTCommentsEx` and `CTPeople`, so a
   re-marshalled comments part lost Word's `mc:Ignorable="w14 w15 ..."`. Now kept (a test).
3. **`w15:CTPerson.contact` was declared required** though Word omits it. Now optional.

## 10. Implementation notes: phase I (2026-09-15)

`src/office-js/` behind a new subpath `@docx4j/core-ts/office-js` (`exports` `./office-js`, with
`types` and `import` as the others; `test/nodenext/consumer.mts` imports it): `errors.mts`
(`NotSupportedError`, `ItemNotFoundError`, `ValueNotLoadedError`), `enums.mts`, `proxy.mts`
(`ClientResult`, the collections, `Wrapper`, `unwrap`, `nullObject`), `document.mts` (`Document`,
`DocumentProperties`), `run.mts` (`RequestContext`, `run`), `extras.mts` (members the shim adds
over a view), `fragment.mts`, `supported.mts` with the generated `supported.generated.mts`, and
`toApiScript.mts`, which is also exported from `./model` (and so from `.`). The shim itself is
**not** in `src/index.mts`: an add-in bundle that wants only the content API never pulls the
proxies in. Nine tests in `test/office-js.test.mjs`; the README has a "Use in Node" section.

What is in:

- **`Word.run(pkg, fn, options?)`**, the package first since there is no host document. It
  unmarshals the main document part (and, unless `unmarshalSideParts: false`, the core and
  extended properties and the settings parts) before the callback, calls it with a proxied
  `RequestContext`, and syncs once more at the end. `context.document.body` is the package's
  `Body`; `getSelection()` returns `options.selection`; `properties` is `DocPropsCorePart` and
  `DocPropsExtendedPart` in Office JS's vocabulary (`title`, `author` = `dc:creator`, `subject`,
  `keywords`, `comments` = `dc:description`, `category`, `lastAuthor`, `revisionNumber`,
  `creationDate`, `lastSaveTime`, `lastPrintDate`, `manager`, `company`, `applicationName`,
  `template`, `security`), creating the part on write; `changeTrackingMode` reads and writes
  `w:trackRevisions`, creating the settings part if absent (the tracking of edits is phase F);
  `getComments()` calls `Body.getComments()` if it exists at run time (phase G) and otherwise
  reports none.
- **`load` / `track` / `untrack`** are no-ops returning the object, on every proxy and on the
  collections and null objects, so an add-in's `load` lines stay. **`context.sync()`** resolves
  what was asynchronous: `getOoxml`, `getXml`, `insertXml` (and phase C's `insertOoxml`) return
  `ClientResult`-shaped objects whose `value` it fills. `Word.run` syncs once at the end, so a
  callback that forgets to is still correct.
- **Collections**: an array of wrapped views with `items`, `getFirst`, `getFirstOrNullObject`,
  `getLast`, `getLastOrNullObject`, `getCount` and the no-ops, so `body.paragraphs.items[0]`,
  `body.paragraphs[0]` and `[...body.paragraphs]` all work. A null object answers
  `isNullObject: true` and throws `ItemNotFoundError` from every other member.
- **Enums** as frozen objects: `InsertLocation`, `Alignment`, `UnderlineType`,
  `ChangeTrackingMode`, `BreakType`, `ContentControlType`, `Style`, `ErrorCodes`, and
  `SearchOptions` (the interface, plus `newObject()`).
- **Proxies**: every object handed out is a `Proxy` over the view. A member the view has passes
  through and its result is wrapped in turn (view, array of views, `ClientResult`); a member it
  does not have throws `NotSupportedError` (`Word.Paragraph.getNextOrNullObject is not supported
  by @docx4j/core-ts`, `code: 'NotImplemented'`), on reads, writes and calls. `unwrap(proxy)`
  gives the view back, and `part` and `package_` are handed out unwrapped so that docx4j code
  keeps working on them.
- **`Word.supported`**: a `Set` of `Class.member` strings. `scripts/generate-supported.mjs` reads
  `test/office-js-subset.ts` and writes `src/office-js/supported.generated.mts`; it is
  data-driven (every `interface` in the file, whatever it is called), so phases C and G extend
  the subset and re-run `npm run generate` with no change here. The generated file is committed,
  so the build does not depend on the script; `npm test` regenerates it (`pretest`) and
  `--check` fails when it is stale. `supported.mts` adds the shim's own surface (the context,
  the document, the collection members and the `load` no-ops) to the generated half.
- **`toApiScript(target, options?)`** over a `Body`, a `Paragraph`, a `Range`, a `w:p` / `w:tbl`
  element or an array of them: `insertParagraph` with the text of a leading unformatted run,
  then `style`, `alignment`, the indents and spacing in points and `outlineLevel`, then one
  `insertText` per run with the `Range.font` assignments that differ from the previous run, and
  `insertBreak` for `w:br`. It falls back to ``await body.insertXml(`...`, 'End')`` with the
  marshalled fragment, preceded by a comment saying why, for anything else — and the decision is
  taken before a line is emitted, so a paragraph comes out whole either way.

Departures and deferrals, all deliberate:

- **`Word.run` takes the package**, and `Word` is a plain object, not a namespace with the whole
  Office JS surface. `Word.run(fn)` without a package cannot mean anything here.
- **Calls act at once; `sync()` only resolves promises.** Office JS queues them. This is section
  3.1's decision, and the observable difference is that a mutation is visible before the sync.
- **`ClientResult` is awaitable** (`then` delegates to the underlying call), which Office JS's
  is not. Without it `await body.insertXml(...)` — how the content API and `toApiScript`'s output
  read — would not wait, and the insertions would land out of order. The Office JS idiom
  (`const r = body.getOoxml(); await context.sync(); r.value`) works unchanged, and `value`
  before the sync throws `ValueNotLoadedError`.
- **`getOoxml()` is the shim's, not the views'** (section 7 left it out). On a `Body` it is
  `OpcPackage.saveFlatOpc()`, which is exactly Word's whole-document `pkg:package`; on a
  `Paragraph` or a `Range` it is the bare `w:p` fragment, because wrapping a fragment in a
  package with the styles it needs is phase C's `insertOoxml` work. A `Range` also gains
  `getXml()`, which marshals a copy of its paragraph trimmed to the span (`fragment.mts`).
- **`document.properties` and `changeTrackingMode` read synchronously**, so `Word.run`
  unmarshals `docProps/core.xml`, `docProps/app.xml` and `word/settings.xml` when they are
  present, which marks them for re-marshalling even if the callback never reads them. Pass
  `{ unmarshalSideParts: false }` to keep those parts byte for byte; reads then report nothing
  and writes throw with that message. Everything else obeys CR-001's rule.
- **`changeTrackingMode` is `'Off'` or `'TrackAll'`**: `w:trackRevisions` has no "mine only".
  Writing `'TrackMineOnly'` sets `w:trackRevisions`, as Word does for a document it later filters
  by author.
- **`Word.Style` uses Office JS's values** (`'Heading1'`), which `styleBuiltIn`'s setter accepts;
  at the time its getter still returned the spaced form (`'Heading 1'`, section 7). Corrected the
  next day, section 11; `toApiScript` now emits `styleBuiltIn` for a built-in style and `style`
  with the display name otherwise.
- **`toApiScript` fidelity.** A `w:tab` is emitted as `insertText('\t')`, which writes a tab
  character rather than a `w:tab` (the text model reads both as `\t`); `w:proofErr`,
  `w:lastRenderedPageBreak`, `w:bookmarkStart` and `w:bookmarkEnd` are dropped; a `w:br` becomes
  a run of its own. Everything else that a verb cannot express falls back to `insertXml`: any
  `w:pPr` beyond `pStyle`, `jc` (left/center/right/both), `ind` (left/right/firstLine/hanging),
  `spacing` and `outlineLvl` — the paragraph mark's `w:rPr` included; any `w:rPr` outside the
  `Font` vocabulary, `w:rStyle` included, since `Font` has no `style` member; `w:spacing` with a
  `w:lineRule` other than `exact`, because `lineSpacing` writes `exact`; and a run that drops a
  direct size after one that set it, because `Font.size = 0` writes `<w:sz w:val="0"/>` rather
  than removing it. A `Range` emits its runs only, without its paragraph's properties.
  `insertTable` is emitted only when `Body.prototype.insertTable` exists (phase C) and the table
  is a plain grid of single-paragraph text cells; until then a table is `insertXml`.
- **The emitted script is content-API code, not shim code**: run it against a `Body` (or the
  shim's proxied body, since `ClientResult` is awaitable) inside an async function, which is what
  the test does with `new Function('body', 'return (async () => {' + script + '})()')`.

For the objects package's next CR (`toSource` in `builders/wml`): what this one wants from it is
the complement, not the same thing. `toApiScript` needs a way to say "this element is beyond the
verbs, emit it as source": `toSource(element)` giving the `el.p({ ... })` / `p([r('x')])` calls
would be a better fallback than a marshalled XML string for a reader, and the two generators
should share the shape of their output (statements, a variable per element, stable names). The
pieces it should expose: `toSource(element, { variable, factory: 'el' | 'sugar' })` returning
statements; a predicate `isSugarExpressible(element)` so a caller can choose between `p('x')` and
`el.p({...})`; and the run-formatting inverse of `applyRunOptions`, which `readRunOptions`
already is, so that `r('x', { bold: true })` can be emitted instead of an `rPr` literal. With
that, `toApiScript`'s fallback becomes `body.insertElement(<source>, 'End')` and the XML string
is only for what neither can type.

## 11. Correction: `style` and `styleBuiltIn` (2026-09-16)

Section 3.1 had `style` as the style id and `styleBuiltIn` as the id with spaces inserted, and
phases B, C and I implemented that. Office JS means the opposite: `style` is the style's display
name (`'Heading 1'`, localised in Word) and `styleBuiltIn` a `Word.Style` value (`'Heading1'`,
`'TableGrid'`), reading `'Other'` for a style that is not built in and refusing to be set to it.
The section 3.4 promise is that a function written against the subset runs against both, so
the values have to agree, not only the types; there was no reason for the departure beyond the
tree holding the id. Fixed in `Paragraph`, `Range`, `Table` and `toApiScript`:

- `style` reads the display name: the styles part's `w:name` when that part is unmarshalled
  (nothing is unmarshalled for it), with Word's stored lower-case built-in names (`heading 1`,
  `toc 1`, `annotation text`) mapped to the display names (`Heading 1`, `TOC 1`, `Comment Text`)
  through docx4j's `KnownStyles.xml` list; otherwise derived from the id by inserting spaces,
  which is exact for the built-ins because Word derives the id from the English name. Setting
  accepts a display name, a stored name or, as an extension, an id; resolved against the styles
  part when unmarshalled, else by removing spaces.
- `styleBuiltIn` reads the `Word.Style` value for the id (`Toc1` for Word's `TOC1`) or `'Other'`;
  setting takes a `Word.Style` value (leniently the spaced name too) and writes Word's id spelling;
  `'Other'` throws `RangeError`. `BUILT_IN_STYLES` in `src/model/content/styles.mts` is the list,
  and a test keeps `Word.Style` in `office-js/enums.mts` equal to it.
- `styleId` is the docx4j-named extension for the id (`w:pStyle`, `w:tblStyle`) on `Paragraph`,
  `Range` and `Table`, for code that thinks in ids; `outline()` keeps reporting ids.
- `toApiScript` emits `styleBuiltIn = 'Heading1'` for a built-in and `style = '<name>'` otherwise.

## 12. Implementation notes: phase E (2026-09-16)

Custom XML, XML mapping and the typed content controls, as sections 3.5 and 3.6 specify them.
A new directory `src/model/customxml/`, exported from `.` and `./model`: `xpath.mts` (the
`XPathEngine` interface, the default engine, the prefix-mapping strings and the canonical XPath of
a node), `CustomXmlPart.mts` (`CustomXmlPart`, `CustomXmlNode`,
`CustomXmlPrefixMappingCollection`), `CustomXmlPartCollection.mts` (`pkg.customXmlParts`, `add`,
`applyBindings`, `updateFromContentControls`), `XmlMapping.mts`, `kinds.mts` (the kind-specific
views) and `insert.mts` (the `w:sdt` builder and the id allocator behind `insertContentControl`).
`src/model/content/ContentControl.mts` gains the phase E members; `Body`, `Paragraph` and `Range`
gain `insertContentControl`; `WordprocessingMLPackage` gains `customXmlParts` and `xpathEngine`;
`DefaultXmlPart` gains `parseDocument` / `parsedDocument` / `markModified`. Eleven tests in
`test/customxml.test.mjs`, one new fixture (`invoice2013.docx`), `test/office-js-subset.ts`
extended with `CustomXmlPart`, `CustomXmlNode`, `XmlMapping`, the kind views, the collection and
the new `ContentControl` members, and `test/README.md` a manual Word check (9).

What is in:

- **The XPath engine** (section 3.6). `XPathEngine` is `select`, `selectValue`, `ready()` and
  `isReady`; `DefaultXPathEngine` uses `document.evaluate` when the runtime has it and otherwise
  `import('xpath')`. `xpath` is an **optional peer dependency** (open question 7, as recommended)
  and a devDependency here; the import specifier is a variable, so a bundler does not follow it and
  a consumer without the package still type-checks.
- **`pkg.customXmlParts`**: `load()`, `items`, `getByNamespace`, `getItem` (case-insensitive, with
  or without braces), `add`, `applyBindings()`, `updateFromContentControls()`. `CustomXmlPart` has
  `id`, `namespaceUri`, `builtIn`, `documentElement`, `namespaceManager`, `schemaCollection`,
  `getXml`, `setXml`, `selectNodes`, `selectSingleNode`, the four element and attribute methods,
  `delete()` and `part`; `CustomXmlNode` has the whole node model of section 3.5, including the
  canonical `xpath` and both forms of `appendChildNode` (open question 8, as recommended).
- **`XmlMapping`** on every content control, over `w:dataBinding`: `isMapped`, `xpath`,
  `prefixMappings`, `storeItemID`, `customXmlPart`, `customXmlNode`, `setMapping`,
  `setMappingByNode`, `delete`. `add()` follows docx4j's `AbstractMigrator.addPropertiesPart`:
  `/customXml/itemN.xml` with `/customXml/itemPropsN.xml`, a brace-wrapped upper-case random UUID
  as the `ds:itemID`, `ds:schemaRefs` from the document element's namespace, and the data part's
  relationship **from the main document part** (Word silently drops a custom XML part the main part
  does not relate to). Since CR-020 (2026-11-02): `customXmlPart` is the part the binding resolves
  to, the one its `w:storeItemID` names or, where that names none, the one its XPath fits, as Word
  repairs it; and `isMapped` is `true` only where the XPath selects a node there (CR-020 D8, as Office
  JS reports check 73b's B4), so it needs the parts parsed (`await pkg.customXmlParts.load()`), as
  `customXmlNode` does. `dataBinding` says whether the control carries a binding at all.
- **The typed kinds**: `checkboxContentControl` (w14 `CTSdtCheckbox`), `datePickerContentControl`,
  `dropDownListContentControl` and `comboBoxContentControl` (`listItems`, `addListItem`,
  `deleteAllListItems`), `pictureContentControl`, `repeatingSectionContentControl` (w15
  `CTSdtRepeatedSection`, with `insertItemAfter`), `groupContentControl`, plus `placeholderText`,
  `appearance`, `color`, `cannotDelete`, `cannotEdit`, `removeWhenEdited` and the `findProperty` /
  `putProperty` / `removeProperty` extensions they are built on.
- **`insertContentControl(kind?)`** on `Body` (wraps the body's content), `Paragraph` (wraps the
  paragraph) and `Range` (wraps the runs, splitting at the boundaries as `Range.font` does), with a
  `w:id` free in the document and a `w:sdtPr` typed for the kind.

The **asynchrony decision** (section 3's rule, "only what marshals or unmarshals is asynchronous"):
loading the `xpath` package is asynchronous, so the engine is **warmed once** — `await
pkg.customXmlParts.load()`, which parses every custom XML part's DOM and awaits
`pkg.xpathEngine.ready()` — and everything after it is synchronous, as Office JS is. Before that,
`items` (and so `getItem`, `getByNamespace`) throws `Custom XML part ... is not parsed yet: await
pkg.customXmlParts.load() once`, and an engine call throws `The XPath engine is not ready yet`. In
a browser or a Word add-in `document.evaluate` is native, so the engine is ready from the start and
only the DOM parse needs the await. `applyBindings` and `updateFromContentControls` are
asynchronous because they unmarshal the main document part (and the headers and footers).

Departures and deferrals, all deliberate:

- **A bound control's `insertText` writes through to the custom XML node.** The 2026-09-16 Word
  acceptance run (check 7) found that replacing a bound control's text does not show, because Word
  refreshes a bound control from the custom XML part when it opens the document. So
  `ContentControl.insertText` now makes the same write as `updateFromContentControls()` when the
  mapping resolves; when the XPath engine is not warm (nobody called `load()`) the write is skipped
  silently and the explicit `updateFromContentControls()` is the fix. Nothing else in the content
  API writes through: an edit made on the control's paragraph, or through `Range`, is a document
  edit, and `updateFromContentControls()` is how it reaches the data.
- **Containers are never bound.** docx4j binds anything that is not explicitly rich text, which for
  a `w15:repeatingSection` would replace the repeat with one run. `applyBindings` and
  `updateFromContentControls` skip `RepeatingSection`, `RepeatingSectionItem`, `Group` and
  `BuildingBlockGallery`, and any control that holds a table or another control: their children
  carry the values. Word's own repeat semantics (a section per node of a node set) are OpenDoPE's
  `OpenDoPEHandler` work and are not in this phase.
- **Pictures and explicit rich text are not bound** (either way). docx4j replaces the `a:blip`
  embed from base64 image data, and writes a whole flat OPC package into a rich-text binding; both
  are worth their own change request, and both are counted as `skipped` in the result rather than
  failing.
- **Dates are formatted, checkboxes and lists round trip by value.** `applyBindings` formats the
  bound value with `w:dateFormat` in the `w:lid` locale (`formatDate`, the .NET vocabulary docx4j
  maps to `SimpleDateFormat`) and sets `w:fullDate`; a checkbox gets `w14:checked` and Word's ☒/☐
  glyph run in MS Gothic, taking the glyphs from `w14:checkedState` / `uncheckedState` when the
  control has them (docx4j ignores those, an explicit TODO there); a list shows the `displayText`
  of the entry whose `value` matches and records `w:lastValue`. The reverse writes `true`/`false`
  for a checkbox, the entry's `value` for a list and the stored `w:fullDate` form for a date —
  docx4j writes the rendered glyph and skips dates entirely, which loses the data's meaning.
- **`applyBindings` keeps docx4j's shapes otherwise**: the value is trimmed; the run properties
  come from `w:sdtPr/w:rPr`, not from the existing runs; an empty value gives docx4j's placeholder
  run (`w:rStyle` `PlaceholderText`, "Click here to enter text.") and sets `w:showingPlcHdr`;
  `xml:space="preserve"` only for a leading or trailing space; a multiline `w:text` control turns
  newlines into `w:br` runs and a single-line one drops them. It differs in two places: the content
  goes into the **first paragraph** of a block, row or cell control, keeping its `w:pPr` and the
  rest of the structure, rather than reducing a `w:tr` or `w:tbl` to one cell as docx4j does; and
  `w:placeholder` is **kept** (docx4j always removes it), since it names the glossary part Word
  shows the placeholder from.
- **Bindings are read from `w:dataBinding` only.** docx4j prefers the OpenDoPE XPaths part
  (`od:xpath=x1` in `w:tag`, resolved through `/customXml/itemN.xml`); here the control's own
  `w:dataBinding` is the mapping, which is what Word writes and what Office JS's `XmlMapping`
  reports. The invoice fixture's three bindings resolve either way. OpenDoPE's conditions, repeats
  and `od:Handler` are a separate piece of work.
- **The three well-known docProps store item ids** (`{6C3C8BC8-...}` core, `{6668398D-...}` app,
  `{55AF091B-...}` cover page) are not special-cased as docx4j does: a binding to them resolves
  only if the package really has that custom XML part.
- **`getXml()` is synchronous** and returns the string, where Office JS returns a `ClientResult`: a
  custom XML part is a DOM here, so nothing is marshalled. The subset file declares it that way.
- **The XPath-addressed mutators take `namespaceMappings` last** (`insertElement(xpath, xml,
  namespaceMappings?, index?)`, `insertAttribute(xpath, name, value, namespaceMappings?)`), as
  section 3.5 specifies, where Office JS's desktop-only forms put it second. They are therefore
  left out of `test/office-js-subset.ts` (the section 3.4 promise), with a comment saying why;
  everything else in the custom XML model is in it and asserted assignable.
- **`CustomXmlPart.delete()` unlinks the mappings it can reach**: the controls of the parts that
  are already unmarshalled. A document whose main part was never read keeps its `w:dataBinding`
  elements, which then name a part that is gone — Word treats those as unbound.
- **`placeholderText`** reads the control's own text while it is showing its placeholder and writes
  by replacing the content and setting `w:showingPlcHdr`; it refuses when the control holds
  content, so that a value is never lost. Word keeps the placeholder text in a glossary document
  part (`w:placeholder/w:docPart`); creating glossary parts is not in this phase.
- **Reading a custom XML part no longer costs its byte-for-byte round trip.** `DefaultXmlPart`
  separates "parsed for reading" from "adopted as the part's content": `parseDocument()` parses,
  `parsedDocument` is the synchronous accessor the views read, and `markModified()` (which every
  mutation of a node view calls) is what makes the part re-marshal. `getDocument()` keeps its old
  meaning — parse and adopt — so phase G's w16cex editing is unchanged. A test loads the invoice,
  reads every custom XML part and asserts the four parts come back byte-identical.
- **`insertContentControl` at range level refuses a span that crosses run holders** (a hyperlink, a
  tracked insertion), naming the reason, rather than producing a `w:sdt` that spans a boundary Word
  would reject; and `RepeatingSection` is refused at run level. A `Range` whose start equals its end
  gets an empty control at that position.
- **Nothing was added to the `Word` shim.** `context.document.customXmlParts` would mean editing
  `src/office-js/document.mts`, which phase F is changing in parallel; the collection is reachable
  as `unwrap(context.document).package_.customXmlParts` in the meantime, and wiring it is a small
  follow-up.
- **No fixture in the docx4j checkout has a drop-down, combo box or group control**, so those kinds
  are exercised on documents this package builds (`insertContentControl` then the kind view);
  `invoice2013.docx` covers the checkbox, the date, the picture and the two `w15` repeating
  sections on a document Word wrote.

Objects-package gaps found (candidates for a CR there; none blocked this phase):

1. **No builder for `w:sdt`** (closed in objects 0.1.4, section 15: `sdt`, `sdtPr`, `nextSdtId`).
   `builders/wml` had `p`, `r`, `t` and `tbl` but nothing for a content
   control, so `insert.mts` wrote the four `w:sdt` forms and their `w:sdtPr` over the generated
   factories here. `sdt(content, { kind, tag, title, id })` (and the `sdtPr` half) needs only the
   tree, so it belongs there next to `tbl`, as phase C said of `drawingFor`.
2. **`SdtPr`'s properties are a choice list** (closed in objects 0.1.4, section 15: `sdtProperty`
   and `sdtKindOf`). `rPrOrAliasOrLock` is a union of
   `TypedNamedValue<...>` typed element by element (it matches docx4j's own choice list, the objects
   session notes), so reading `w:tag` or `w14:checkbox` means a search by local name and a cast
   (`findProperty` here). The helpers of the objects package's CR-003 (`sdtProperty`, `sdtKindOf`)
   replaced them; not a compiler change.
3. **`w14:checkbox`'s `checked` was `CTOnOff` with `val?: string`** (closed in objects 0.1.3,
   section 14: docx4j CR-018 retyped it to `xsd:boolean`, so `val` is a boolean and `w14:val="1"`
   in a document unmarshals to `true`).
4. **No `xs:anyAttribute` escape on `DatastoreItem`** (closed in objects 0.1.3: `otherAttributes`).
   The properties part is still read from its DOM here, since nothing needs it typed.

## 13. Implementation notes: phase F (2026-09-16)

Change tracking and `replaceText` (section 3.7). New files
`src/model/content/tracking.mts` (the `ChangeTracker`, the markup writers and the
`w:rPr` / `w:rPrChange` conversions) and `src/model/content/TrackedChange.mts` (the views,
accept and reject); the mutation paths of `Paragraph`, `Range`, `Font`, `Body` and
`tree.mts` grew a tracked branch; `Table.mts`'s row mutations and `Comment.mts`'s marker
placement were adapted; `WordprocessingMLPackage` gained `trackedChangeDate`,
`changeTrackingMode`, `changeTracker` and `getTrackedChanges()`, and the shim's
`document.changeTrackingMode` now delegates to the package. Twenty tests in
`test/tracking.test.mjs`, one new fixture (`test/fixtures/tracked-changes.docx`), and
`test/office-js-subset.ts` now also asserts `TrackedChange`, `getTrackedChanges()` on
`Body`, `Paragraph`, `Range` and `Document`, and `changeTrackingMode` on `Document`
(`npm run generate` has rewritten `supported.generated.mts` accordingly).

What is in:

- **`pkg.changeTrackingMode`** (`Off` | `TrackAll` | `TrackMineOnly`) over `w:trackRevisions`
  in the settings part, which is created when the document has none. The revision author is
  phase G's `pkg.author` (the `Author` of section 9; only its `name` reaches `w:author`), so a
  comment and a revision made in one session carry one identity; `pkg.trackedChangeDate` is an
  optional fixed date. `pkg.changeTracker` is the tracker every mutation asks its `Body` for,
  and `pkg.getTrackedChanges()` is Office JS's `document.getTrackedChanges()` over the body.
  The shim's `document.changeTrackingMode` (phase I) is now a delegation to the package, with
  nothing of its own but the "settings part not unmarshalled" guard `Word.run` needs.
- **Every mutation writes revision markup when the mode is on**, in the paragraph-level
  primitives, so `Range`, `Body` and later phases inherit it: `Paragraph.splice` (behind
  `insertText`, the `text` setter, `Range.insertText` and `Range.delete`) deletes as a
  `w:del` and inserts as a `w:ins`; `Body.insertElement` (behind both `insertParagraph`s and
  `insertXml`) marks an inserted paragraph's mark and wraps its runs, and marks every row and
  paragraph of an inserted table; `Paragraph.delete()` moves the content into a `w:del` and
  marks the mark deleted; `Font` and the paragraph property setters record `w:rPrChange` and
  `w:pPrChange`; `Table.addRows`, `TableRow.insertRows`, `Table.deleteRows`, `TableRow.delete`
  and `Table.delete` go through `ChangeTracker.markRowInserted` / `markRowDeleted`, which write
  `w:trPr/w:ins` and `w:trPr/w:del` (a deleted row stays in the tree until the change is
  accepted) **and, since the acceptance run of 2026-09-19, the row's content too** — see the
  row-revisions note at the end of this section. `Table` and `ContentControl` needed no tracked
  branch of their own beyond the rows: their text edits already run through `Paragraph.splice`
  and `Body.insertText`.
- **Word's rules**, not just the markup: a run already inside a `w:ins` by the same author is
  extended rather than nested in another one; deleting text that author had inserted takes it
  back instead of nesting a `w:del`; a replacement writes the `w:del` first and the `w:ins`
  after it; `w:t` becomes `w:delText` and `w:instrText` becomes `w:delInstrText`; runs are
  split at the boundaries of the span, as `Range.font` already did, so that a partly deleted
  run is not wholly deleted.
- **`TrackedChange`** over `w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`, `w:rPrChange`,
  `w:pPrChange`, the two paragraph-mark forms and the two row forms: `type`, `author`,
  `date`, `text`, `accept()`, `reject()`, `getRange()`, and `id`, `element` and `target` as
  extensions. `getTrackedChanges()` on `Body`, `Paragraph` and `Range`; `acceptAll()` and
  `rejectAll()` on `Body`. Accepting follows docx4j's
  `org.docx4j.convert.out.common.preprocess.AcceptTrackedChanges`: a `w:ins` is unwrapped, a
  `w:del` removed, a deleted paragraph mark joins its paragraph with the next (the joined
  paragraph keeps the first one's content and `w14:paraId` and takes the second one's
  properties), a deleted row removed.
- **`{ view: 'original' }`** on `Body.getText()` and `Paragraph.getText()`: the tree with
  `w:del` and `w:moveFrom` counted and `w:ins` and `w:moveTo` skipped. `segmentsOf` and
  `runsOf` in `tree.mts` take the option, and a segment now reports the `w:ins` / `w:del` it
  is inside (`TextSegment.revision`), which is what the tracked primitives work from.
- **`replaceText(find, replace, options?)`** on `Body`, `Paragraph` and `Range`: `search`
  then `insertText(replace, 'Replace')` from the last match to the first, returning the
  count, tracked or not.

Departures and deferrals, all deliberate:

- **Revision ids and comment ids are separate spaces, deliberately.** Revision ids come from a
  per-package counter one above the highest `w:id` on a `CTMarkup` in the parts already
  unmarshalled — the one annotation id space of ECMA-376 17.13.5.4, which revisions, bookmarks,
  comment range marks and permissions share. `w:comment/@w:id` is **excluded** from the scan
  (`MARKUP_TYPES` in `tracking.mts` leaves `org_docx4j_wml.Comments.Comment` out), because it
  is a different space: phase G keeps its own allocator (`nextCommentId` in `comments.mts`,
  which counts `w:comment` ids and the markers in the body) and the two never have to agree.
  They do share `pkg.author`.
- **A comment is not a revision.** `Range.insertComment` writes its markers and its reference
  run straight into the run arrays, never through `splice`, so it is not tracked as a text
  insertion — which is what Word does too. `placeAround` in `Comment.mts` now also hoists the
  markers out of a `w:ins` or `w:del` the anchor run sits in (`markerSite`), so that the
  reference run is never itself inside an insertion and accepting or rejecting the revision
  leaves the comment where it is. The cost is that a comment on part of an insertion widens to
  the whole of it, which is what the document shows once the insertion is accepted anyway.
- **`comments.mts`'s marker walk had to learn the revisions.** `RUN_HOLDERS` in `tree.mts` no
  longer contains `RunIns` and `RunTrackChange` (they are the new `REVISION_HOLDERS`, which
  `segmentsOf` treats by view), so the walk that finds comment markers and their offsets now
  descends into a `w:ins` or `w:moveTo` explicitly — the accepted view, which is the view the
  offsets are in.
- **Deleting a content control is not tracked.** `ContentControl.delete()` removes the `w:sdt`
  outright even while tracking is on: its content is not text, and Word records such a change
  as the deletion of what the control held rather than of the control. Its `insertText`,
  `insertParagraph` and `search` all run through the paragraph primitives and are tracked.
- **`changeTrackingMode` reads and writes synchronously**, so on a loaded package whose
  settings part has not been unmarshalled the getter reports `Off` until
  `await pkg.getChangeTrackingMode()`, and the setter defers the `w:trackRevisions` write to
  `saveTo` (it is applied there and then when the part is already unmarshalled, or absent).
  This keeps the CR-001 rule that the settings part is unmarshalled only when the mode is
  read or written. The async pair `getChangeTrackingMode()` / `setChangeTrackingMode()`
  mirrors `body` / `getBody()`.
- **`TrackMineOnly` is stored as `TrackAll`.** `w:trackRevisions` is a flag, so a file cannot
  tell the two apart; a document that has it on reads back as `TrackAll`. The distinction
  only matters once a second author edits the same package, which is Office JS's concern and
  not this package's.
- **An inserted paragraph carries its own mark.** Word, splitting a paragraph, marks the
  *first* paragraph's mark as inserted and leaves the new paragraph the original mark;
  `insertParagraph` marks the mark of the paragraph it added. The accepted and the rejected
  document are the same either way, and the edit stays on the element that was added. The
  one place it shows is rejecting an insertion at the end of a container, where there is no
  paragraph after it to join with: the paragraph goes, or stays, as Word has it for that
  container (section 79.2; before, it was joined into the one before it).
- **`Range.getText({ view: 'original' })` throws**, because a range's offsets are
  accepted-view offsets; read the original view on the `Paragraph` or the `Body`. For the
  same reason `search` has no `view` option: a `Range` it returned could not be edited.
  A `Body`'s original view is text-level, not structural — a paragraph inserted whole still
  contributes its (empty) line.
- **`Body.text` still shows a paragraph whose mark is deleted** as its own line, since the
  join only happens on accept. Word shows it the same way while the change is pending.
- **A deleted row stays in the tree.** `Table.deleteRows`, `TableRow.delete` and
  `Table.delete` mark rows rather than removing them while tracking is on, so `rowCount` and
  `values` still report them until the change is accepted, exactly as Word shows them. That is
  the one place where a tracked call's return value differs from the untracked one.
- **`style` is set through `styleId`, and both record `w:pPrChange`.** The section 11
  correction made `style` the display name over `styleId`; the tracking hook sits in the one
  private `pPr()` accessor every paragraph-property setter goes through, so `style`,
  `styleBuiltIn`, `styleId`, `alignment`, the indents, the spacing and `outlineLevel` all
  record the original once, on the first write.
- **`Body.clear()` marks everything deleted** while tracking is on (every row's `w:trPr` takes
  a `w:del` and every paragraph is deleted), which is also what `insertText(text, 'Replace')`
  does before adding its paragraph. Accepting that leaves the empty paragraph whose mark could
  not join with a following one (the one before a table, say) — docx4j's
  `AcceptTrackedChanges` leaves the same, since a mark only ever joins with the paragraph
  after it.
- **Editing deleted text is refused** by `ChangeTracker.assertEditable`, which throws naming
  the author. In practice it is unreachable through the views, because the accepted text
  model never surfaces a `w:del`; it guards the primitives for callers that build their own
  segments. Deleting a paragraph whose mark is already deleted throws too.
- **`acceptAll()` and `rejectAll()` are one pass in reverse document order**, not docx4j's
  recursive rewrite: a paragraph join then never disturbs a change still to do. Unlike
  docx4j's `AcceptTrackedChanges`, which is a conversion preprocessor and leaves formatting
  revisions alone (the current properties are what the document shows), accepting here also
  drops `w:rPrChange` and `w:pPrChange`, which is what accepting means for a document that
  is saved again.

### Row revisions: the whole row, not just its `w:trPr` (acceptance run of 2026-09-19)

Word showed a tracked row **deletion** with nothing struck out (`check10.docx`, finding 2 of
`test/README.md`'s acceptance record). Word writes a deleted row as `w:trPr/w:del` **and** the
cells' content deleted with it: every run in a `w:del` with its `w:t` turned into `w:delText`,
and every paragraph mark carrying `w:pPr/w:rPr/w:del`. Only the `w:trPr` was written, so the row
was marked but its text still read as present, and Word had nothing to strike through. An
inserted row already did the symmetric thing (`markRowsInserted` marks each paragraph and wraps
its runs in `w:ins`), which is what made the asymmetry visible.

- **`markRowsDeleted` in `Table.mts`** is now the mirror of `markRowsInserted`: `markRowDeleted`
  for the `w:trPr`, then `Paragraph.markDeletedInPlace(tracker)` on every paragraph of every
  cell, and itself again on the rows of a nested table. `markDeletedInPlace` is the same pair of
  primitives `Paragraph.delete()` uses — `deleteText(tracker, 0, length)` and
  `markParagraphDeleted` — without its "take back my own insertion" step, which would remove the
  paragraph element and leave a `w:tc` with no block-level child.
- **One change per row, as Office JS reports it.** `Body.getTrackedChanges` now collects the
  revision markup inside a row that is itself a revision into that row's `TrackedChange`
  (`target.inner`) instead of listing it separately: a deleted row is one `Deleted` row change,
  an inserted row one `Added` row change, whatever their cells carry. Decided this way because
  Office JS's `TrackedChange` for a row is the row, because listing a dozen inner changes for one
  user action reads as a dozen changes in any UI over this API, and because it keeps the
  insertion and deletion sides symmetric (the inserted-row case was already listing its inner
  `w:ins`). A row carrying no revision of its own still reports its cells' changes as before.
- **Accept and reject apply the inner markup with the row**: accepting a deleted row removes it
  and everything in it; rejecting one drops the `w:trPr/w:del` and rejects the inner changes, so
  the text comes back as `w:t` and the marks lose their `w:del`; accepting an inserted row drops
  the `w:trPr/w:ins` and accepts the inner insertions (otherwise the row would keep a `w:ins`
  around every run); rejecting one removes the row. Both directions are applied last-first, as
  `acceptAll` is.
- **`TrackedChange.text` of a deleted row** reads the original view (`rowText(tr, 'original')`,
  a line per paragraph): the builders' `textOf` is the accepted view, in which a deleted row's
  content, now that it is `w:delText`, is empty.

Objects-package gaps found (candidates for its own CR, worked around here):

- `w:rPrChange/w:rPr` is `CTRPrChange.RPr`, an untyped `egrPrBase` element list, while `w:rPr`
  is `RPr` with named properties, and nothing converts between them. `rPrElements` and
  `rPrFromElements` in `tracking.mts` do it by name through `el/org_docx4j_wml`, in the
  schema's EG_RPrBase order. The w14 effects (`w14:glow`, `w14:shadow`, `w14:reflection`,
  `w14:textOutline`, `w14:textFill`, `w14:scene3D`, `w14:props3D`, `w14:ligatures`,
  `w14:numForm`, `w14:numSpacing`, `w14:stylisticSets`, `w14:cntxtAlts`) are dropped from a
  recorded original by `rPrElements` here. Correction (2026-09-16): their scoped wrappers do
  exist, in `factory/org_docx4j_wml` rather than `el`; the objects package's CR-003
  (`rPrToElements` / `rPrFromElements`) covers them and has replaced the copy here: closed in
  objects 0.1.4, section 15, the w14 effects included.
- `runItemsOf` had to learn `accOrBarOrBox`, the name docx4j gives `w:moveFrom` and
  `w:moveTo`'s run list (`RunTrackChange`), alongside `customXmlOrSmartTagOrSdt`. Closed in
  objects 0.1.3: `builders/wml` exports a structural `runItemsOf` with the three names and the
  run-level `sdtContent` case, and `tree.mts` re-exports it (section 14).
- `deepCopy` of a `w:pPr` into `w:pPrChange` needs the copy's `TYPE_NAME` changed to
  `org_docx4j_wml.PPrBase`, or the marshaller writes `xsi:type="w:CT_PPr"` on it (valid but
  not what Word writes). A `deepCopyAs(value, typeName)` would say this plainly. Closed in
  objects 0.1.4, section 15: `deepCopyAsSync(pPr, 'org_docx4j_wml.PPrBase')`.

## 14. Upgrade to objects 0.1.3 (2026-09-16)

`@docx4j/generated-objects-ts` 0.1.3 closes five of the gaps sections 8, 9, 12 and 13 recorded,
and this package now depends on `^0.1.3`:

- `w14:CTOnOff/@val` is a boolean (docx4j CR-018): `kinds.mts`'s `isOn` and the two writes, and
  `insert.mts`'s checkbox init, take booleans; `w14:val="1"` in a document unmarshals to `true`.
- `org_docx4j_w16cex` exists: `CommentsExtensiblePart` (`/word/commentsExtensible.xml`, typed
  `CTCommentsExtensible`, registered by content type, a `DocumentPart` shortcut) replaces the DOM
  code in `parts/wml/comments.mts`; `dateUtc` is an `XmlCalendar`, written with `dateToCalendar`.
  The marshalled attribute order is the model's (`dateUtc` before `durableId`), which Word does not
  mind; the comments test asserts the typed form. Still no part is created when absent.
- `mc:Ignorable` on `w:comments`, `w15:commentsEx` and `w:people` survives a re-marshal (a test;
  `test/README.md` item 8 no longer warns about it).
- `wp:docPr/@title` is typed, so `altTextTitle` round-trips; the cast is gone.
- `runItemsOf` is imported from `builders/wml` (structural: the holder's list under `content`,
  `customXmlOrSmartTagOrSdt`, `accOrBarOrBox` or `sdtContent`), and the local copy is gone.
- `w15:CTPerson.contact` is optional and `DatastoreItem` has `otherAttributes`; nothing here
  changed for either.

Still open, now the objects package's CR-003 phase A in this order: `sdt`/`sdtPr`/`nextSdtId`/
`sdtProperty`/`sdtKindOf`; `tr`/`tc` and `inlinePicture`; `rPrToElements`/`rPrFromElements` and
`deepCopyAs`; `walkAll`. Phase B (`toSource`, `isSugarExpressible`) is unscheduled.

## 15. Upgrade to objects 0.1.4 (2026-09-16)

`@docx4j/generated-objects-ts` 0.1.4 is the objects package's CR-003 phase A: the builders that
were written here first. This package now depends on `^0.1.4` and the seven copies are gone —
`insert.mts` is 27 lines instead of 95, and nothing in `src/model/` builds a `w:sdt`, a `w:tr`,
a `w:tc` or a `wp:inline` by hand any more:

1. **`kindElement`, `sdtPrFor`, `sdtBlockFor`, `sdtRunFor`, `nextControlId`, `checkKind`**
   (`customxml/insert.mts`) are `sdt(content, { kind, id, form })`, `sdtPr(options)` and
   `nextSdtId(root)`. `Body`, `Paragraph` and `Range` pass `form` explicitly ('block', 'block',
   'run'), so the builder's inference from the content never decides here. What is left in
   `insert.mts` is what needs a part or a view: `sdtKindFor` (Office JS's `Unknown` has no kind
   element, as `RichText` has none) and `controlIdScope`, which gives `nextSdtId` the **part's
   whole contents** rather than the body container, so that a control inserted in a cell, a
   header or another control still gets an id free in the part.
2. **`findProperty` and `TYPE_BY_ELEMENT`** (`ContentControl.mts`) are `sdtProperty(sdtPr,
   localPart, namespaceURI = W)` and `sdtKindOf(sdtPr)`; `XmlMapping.mts` and `bindings.mts`
   call the builder too. `ContentControlType` is now `SdtKind | 'Unknown'`, the same union
   spelled once.
3. **`rowElement`'s element building** (`Table.mts`) is `tr(cells, { widths })` over `tc`; the
   two-line adapter that turns `(widths, values)` into the builder's arguments stays, since
   `addRows` and `insertRows` call it per row.
4. **`drawingFor`** (`InlinePicture.mts`) is `inlinePicture(relId, { cx, cy, id, name, descr,
   title })`, and the dml/pic factory imports with it.
5. **`rPrElements` / `rPrFromElements`** (`tracking.mts`) are the builders' `rPrToElements` /
   `rPrFromElements`; `TrackedChange.mts` imports the inverse from `builders/wml` and
   `model/content/index.mts` re-exports both under the builders' names.
6. **The `deepCopy` plus `TYPE_NAME` override in `recordPPrChange`** is
   `deepCopyAsSync(pPr, 'org_docx4j_wml.PPrBase')`, which copies, types the copy as the base and
   drops what `CT_PPrBase` does not declare, so the three `delete`s are gone as well.
7. **`visitReferences`'s traversal** (`ooxml.mts`) is `walkAll(root, visitor, domVisitor)`. Only
   the walking moved: the `REL_ATTRIBUTES` rule for typed objects, the relationships-namespace
   rule for DOM attributes and the "only when the incoming package has that relationship id"
   guard are unchanged.

Observable changes:

- **A repeating section in the run form throws the builder's message**: `Range.insertContentControl('RepeatingSection')`
  now fails with `Error: A repeating section is a block-level control; wrap paragraphs or a table,
  or pass form` instead of a `Docx4JException` saying "insert it on a body or a paragraph". No
  test asserted the old text. `Range.insertContentControl` builds the empty control **before** it
  splits any run, so the refusal still leaves the paragraph untouched.
- **`ContentControl.findProperty` is gone** from the public surface (`sdtProperty(control.sdt.sdtPr, name)`
  replaces it, and is re-exported from `.`, `./model`). Its namespace argument was optional and
  matched any namespace; `sdtProperty` defaults to wml. That is a real difference in one place:
  Word writes **`w15:dataBinding`** on a repeating section and on a rich-text control bound to a
  container (three of the twenty bindings in `invoice2013.docx`), so `XmlMapping.dataBinding`
  asks for both namespaces. The customxml test caught it.
- **A recorded `w:rPrChange` now keeps the w14 run effects** (`w14:glow`, `w14:textFill`, the
  other ten): the builders go through the scoped `createCTRPrChangeRPr*` wrappers, so the
  section 13 note about dropped effects is history.
- **`w:pPrChange/w:pPr` is asserted, not just described**: a new test in `tracking.test.mjs`
  records a change on a paragraph whose `w:pPr` has a style and the inserted mark's `w:rPr`, and
  asserts the original carries the `w:pStyle`, no `w:rPr`, no `w:sectPr` and no `xsi:type`.
- **`InlinePictureOptions` gained `altTextTitle`**, which `addImage` passes to the builder's
  `title` (`wp:docPr/@title`); it is not written when absent, as before. `descr` is still written
  as `""` when no description is given, so existing output is byte for byte what it was.
- Exports: `drawingFor` and `rPrElements` are no longer exported from `./model`; `nextControlId`,
  `sdtPrFor`, `sdtBlockFor`, `sdtRunFor` and `checkKind` are no longer exported from the custom
  XML index. In their place `./model` re-exports the builders `sdt`, `sdtPr`, `nextSdtId`,
  `sdtProperty`, `sdtKindOf`, `tr`, `tc`, `inlinePicture`, `rPrToElements`, `rPrFromElements` and
  `walkAll`, and `deepCopyAs` / `deepCopyAsSync` / `getContextSync` come through the facade
  re-export in `src/index.mts`.

Nothing was kept as a copy. CR-003 phase B (`toSource`, `isSugarExpressible`, for
`toApiScript`'s XML fallback) is still unscheduled there.

## 16. Effective formatting (CR-001 Phase B step 2, 2026-09-19)

`PropertyResolver` landed (CR-001 section 15.1), so the reads section 7 said report direct
formatting now report the formatting that actually applies - the document defaults, the style
chain and the numbering level resolved - which is what Office JS reports and what section 7
promised. Writes are unchanged: they are always direct formatting on the element itself.

Which reads changed meaning:

- **`Font`**: `bold`, `italic`, `underline`, `strikeThrough`, `doubleStrikeThrough`,
  `subscript`, `superscript`, `name`, `size`, `color`, `highlightColor`, on
  `paragraph.font` and `range.font`. `size` is now never 0 for a loaded document (the document
  defaults always state one, and docx4j's 10 pt stands in where they do not); `name` is still
  `''` for a run whose face comes from the theme, until CR-001 Phase B step 4 resolves theme
  references.
- **`Paragraph`**: `alignment`, `leftIndent`, `rightIndent`, `firstLineIndent`, `spaceBefore`,
  `spaceAfter`, `lineSpacing`, `outlineLevel`. A paragraph in a heading style now reports that
  style's `outlineLevel` and spacing rather than 10 and 0.
- **`Alignment` loses `'Unknown'`**: an absent `w:jc` resolves to `'Left'`, as Word lays it out.
  The setter still accepts `'Unknown'` (it removes the element) and the direct read still
  returns it; the union for both is `AlignmentOrUnknown`.

How to get the direct values, unchanged from what these reads used to answer:

```ts
paragraph.getFont({ direct: true }).size;          // 0 when the run states no w:sz
range.getFont({ direct: true }).bold;
paragraph.formatting({ direct: true });            // the eight paragraph properties, direct
paragraph.formatting();                            // ... and effective, in one call
paragraph.effectivePPr;                            // the resolved w:pPr itself
paragraph.effectiveParagraphMarkRPr;               // the mark's resolved w:rPr
```

`toApiScript` still reads the tree directly (a script reproduces markup, not appearance), and
says so at `paragraphProperties`.

A read needs the package's resolver, which is built by `await pkg.getPropertyResolver()` and by
`getBody()`, `paragraphAt()` and `outline()`, which await it; `createPackage()` builds one
before it returns. A `Body` with no package, or one whose package has not built a resolver,
throws `PropertyResolverNotCreatedException` naming `getPropertyResolver()` rather than
silently falling back to direct formatting. This changes the values existing callers see, so it
is a minor-version note.

## 17. Implementation notes: phase H (2026-09-19)

Lists (section 3.9). `src/model/content/List.mts` (`List`, `ListItem` and the functions
`Paragraph` and `Body` call), the members `isListItem`, `list`, `listItem`,
`listOrNullObject`, `listItemOrNullObject`, `startNewList`, `attachToList`, `detachFromList`
and `restartList` on `Paragraph`, `lists` and `listLabels()` on `Body`,
`NumberingDefinitionsPart.makeLive()`, the three enums in the shim, the subset interfaces and
`test/lists.test.mjs` (16 tests) are in. **The labels are docx4j's**: for every paragraph of
every story of all 45 parity goldens - 618 paragraphs, 183 of them numbered -
`paragraph.listItem?.listString` is the `numString` docx4j recorded and `listItem.level` its
`ilvl`, with zero differences.

**What is in.**

- `List` is a view over a `w:numId` and the body it was found through; it resolves the `w:num`
  and the `w:abstractNum` through the numbering part's definitions on every call, so nothing
  goes stale. `id`, `levelExistences`, `levelTypes` (`Bullet` / `Number` / `Picture`, from
  `w:numFmt` and `w:lvlPicBulletId`), `levelExists(level)`, `getLevelString`, `getLevelFont`,
  `getLevelParagraphs`, `paragraphs`, `insertParagraph`, `setLevelNumbering`, `setLevelBullet`,
  `setLevelIndents`, `setLevelAlignment`, `setLevelStartingNumber`, `restart()`, `separate()`,
  and `element` / `abstractElement` / `definition` / `level(n)` as the extensions on to the tree.
- `ListItem` is a view over a paragraph: `level` (read and write), `listString`, `siblingIndex`,
  `getAncestor(parentOnly?)`, `getDescendants(directChildrenOnly?)`, `list`, `paragraph`.
- `isListItem` is `Emulator.numRefFor` (CR-001 section 15.2), so a "List Number" style counts,
  a `w:numId` of 0 does not, and neither does a dangling `w:numId` - all three tested.
- Reads never unmarshal `word/numbering.xml`: they go through the definitions the
  `PropertyResolver` built from a private read. A document whose lists are only read still
  saves the numbering part byte for byte (tested on `numbering-lvlrestart.docx`).

**Departures, and why.**

1. **`startNewList()` is asynchronous** where Office JS's is synchronous. It copies its
   `w:abstractNum` from docx4j's default definitions, which are XML that has to be unmarshalled
   (and a document with no numbering part gets one, whose default contents are unmarshalled
   too). The subset declares `startNewList(): Promise<List>`, which is the convention section
   3.4 already uses for the calls that marshal; `await p.startNewList()` compiles against a Word
   add-in's objects as well. Every other list verb is synchronous, as Office JS has them.
2. **The first write promotes the definitions' tree**, rather than unmarshalling the part a
   second time: `NumberingDefinitionsPart.makeLive()` makes the tree the definitions were built
   over the part's live contents (`setContents`). Unmarshalling afresh would give a second tree
   and leave every `List` view pointing at the first. The part is then re-marshalled on save,
   which is the price of a write and only of a write.
3. **`separate()` is the copy-on-shared rule, and it is public.** A `setLevel*` call copies the
   `w:abstractNum` when another `w:num` names it, gives the copy a fresh `w:abstractNumId` and
   `w:nsid`, drops its `w:styleLink` (which maps a numbering style to one definition), and
   repoints this `w:num` at it. Offering it as a verb lets a caller do the split once before a
   run of writes, and lets `getLevelFont` say what it does.
4. **`getLevelFont(level)` separates first**, so reading it costs the numbering part its
   byte-for-byte round trip. `Font` is a read *and* write view over one `w:rPr`, and the
   supplier it takes cannot tell the two apart; Office JS pairs `getLevelFont` with
   `resetLevelFont`, so it is a write accessor. A read that costs nothing is
   `list.level(n).labelRPr` (or `.rPr`) on the definition.
5. **The restart verb is `List.restart()`**, with `Paragraph.restartList()` as the sugar that
   also attaches the paragraph. `startNewList({ restartFrom })` was the alternative; a restart
   is not a new list (it is the same `w:abstractNum`, which is what makes Word continue the
   numbering), so naming it `startNewList` would have said the wrong thing. It writes a
   `w:lvlOverride` with a `w:startOverride` for **level 0** only: `incrementCounter` resets the
   deeper levels whenever level 0 is used, so one override is enough.
6. **`listString` costs a walk of the story per read.** Word's numbering is a running count, so
   a label cannot be read off the paragraph: the label is `Emulator.getNumber` counted in a
   fresh `NumberingState` walked over the paragraph's story in document order - the rule of
   CR-001 section 15.2, with headers and footers sharing one state and a `w:txbxContent`
   starting its own. `Body.listLabels()` does that walk once and returns a
   `Map<P, ListLabel>` (`listString`, `level`, `numId`, `siblingIndex`, `isBullet`) for every
   numbered paragraph of the story, which is what a caller that wants them all should use.
   The walk is `test/parity.test.mjs`'s `walkNumbering`, which is the Java harness's own.
7. **A header or footer that has not been unmarshalled contributes nothing to the count.**
   The story a footer counts in is shared with every header (and every other footer), and a
   synchronous read cannot unmarshal them. So a footer's label is the number it would have if it
   were the only part read, unless the headers have been read first (`await part.getBody()` on
   each). The golden cross-check reads every story first, which is why it agrees with docx4j
   there; nothing else is affected, since the main story is one part.
8. **`attachToList`, `detachFromList` and `listItem.level` do not refresh the resolver.** They
   write `w:pPr`, not the numbering part, so there is nothing to rebuild; only the writes that
   touch `word/numbering.xml` (`setLevel*`, `separate`, `restart`, `startNewList`) call
   `refreshPropertyResolver()`. All of them go through `Paragraph.pPr()` / `Paragraph.numPr()`,
   which is where a tracked write records `w:pPrChange` - `pPr()` stopped being private for
   that, and a tracked `attachToList` is tested.
9. **`detachFromList` writes `w:numId` 0 when the style still numbers the paragraph.** Removing
   the paragraph's own `w:numPr` would leave a "List Number" paragraph numbered; ECMA-376
   17.9.18's `w:numId` 0 is how Word switches an inherited list off, and is what
   `Emulator.resolve` reads.
10. **`getLevelString` returns the string** where Office JS returns a `ClientResult`: nothing is
    marshalled to answer it (the same reasoning as `CustomXmlPart.getXml`, section 12).
    `levelExistences` is Office JS's array; `levelExists(level)` is the extension beside it.
11. **The null objects are local.** `listOrNullObject` / `listItemOrNullObject` build the same
    proxy `src/office-js/proxy.mts` does for `getFirstOrNullObject`, with the same
    `code: 'ItemNotFound'`, rather than importing it: the content API must not pull the shim's
    proxies into a bundle that only wants the views.
12. **`setLevelBullet`'s six presets** are the characters and faces Word's bullet library uses:
    Symbol F0B7 (solid), Courier New `o` (hollow), and Wingdings F0A7, F076, F0D8 and F0FC
    (square, diamonds, arrow, checkmark). `Custom` takes `charCode` and `fontName`; the font is
    written to the level's `w:rPr/w:rFonts` (ascii, hAnsi and `w:hint="default"`), as Word does.
13. **`setLevelNumbering`'s `formatString`** is Office JS's array of strings and numbers, where
    a number is a 0-based level whose counter goes there: `['(', 0, ')']` is `w:lvlText`
    `"(%1)"`. Without one the level numbers itself with a trailing full stop (`"%<n>."`).
14. **A `w:lvlOverride/w:lvl` for the level being written is removed**, since it would mask the
    abstract level the write goes to; a `w:startOverride` beside it stays (that is the restart).
    `setLevelStartingNumber` removes the level's `w:startOverride` too, for the same reason.

**The shim.** `Word.ListLevelType`, `Word.ListNumbering` and `Word.ListBullet` are in
`src/office-js/enums.mts` and on the `Word` object. Nothing else was needed: `List` and
`ListItem` are classes, so the wrapper proxies them by name like every other view, `body.lists`
and the four paragraph members pass through, and `COLLECTION_ITEM_CLASS` gained
`getLevelParagraphs` and `getDescendants` so that an empty one still names `Paragraph`. The
null objects are plain objects with a `Proxy`, which `isView` leaves alone, so
`isNullObject` reads through the shim as it does directly. `supported.generated.mts` is
regenerated (230 members).

**`toApiScript`.** A direct `w:numPr` is now `p1.attachToList(3, 0);` (and `detachFromList()`
for a `w:numId` of 0) instead of the `insertXml` fallback - the emitter's property pairs gained
a call form. It names the `w:numId` exactly as the existing style assignment names a style id:
both assume the target document defines it. `startNewList()` is **not** emitted: it is
asynchronous, and choosing between the decimal and the bullet set would need the numbering
part, which `toApiScript` does not have (it takes elements as readily as views).

**Objects-package gaps: none.** Everything is built with `factory/org_docx4j_wml`
(`createNumberingNum`, `createNumberingNumAbstractNumId`, `createNumberingNumLvlOverride`,
`createNumberingNumLvlOverrideStartOverride`, `createLvl`, `createNumFmt`, `createLvlLvlText`,
`createLvlStart`, `createJc`, `createPPrBaseInd`, `createCTLongHexNumber`,
`createPPrBaseNumPrNumId`, `createPPrBaseNumPrIlvl`) and `deepCopy` / `unmarshalNode` from the
facade; `linkParents` comes from `builders/wml`. One small thing for the objects package's own
CR when it next opens: `deepCopy` of a `w:abstractNum` is the only place here that needs a
fragment copy of a non-global element, and it works.

**Tests.** `test/lists.test.mjs`: `startNewList` (the part and its relationship created, both
default sets present, 1. 2. 3., and the same after a round trip), the bullet set, `attachToList`
and `level` (1. a. b. 2.), `detachFromList` and the two null objects, `restart` (1. 2. 1. 2.,
the shared `w:abstractNum` and the `w:startOverride`), `setLevelNumbering` /
`setLevelStartingNumber` / `setLevelIndents` / `setLevelAlignment`, `setLevelBullet` including
`Custom`, the copy-on-shared-abstract rule (two lists on one abstract, one edited, the other
unchanged), `siblingIndex`, `getAncestor` / `getDescendants`, `List.insertParagraph`,
`isListItem` through a "List Number" style with the `w:numId` 0 and dangling-id cases, a tracked
`attachToList`, the byte-for-byte round trip of a read-only document, and the golden
cross-check. Two existing tests were updated: `office-js.test.mjs` used `paragraph.listItem` as
its example of an unsupported member (it is supported now) and expected the `insertXml`
fallback for `w:numPr` (a `w:framePr` paragraph is the fallback example instead).

## 18. Phase J, deferred: list labels over a tree, not a part (proposed 2026-09-24, deferred 2026-09-25)

**Requested by** `plutext/docx4j-ts-editor` ED-002 section 10.3 item 2 (E1.c, 2026-09-23).

**The problem.** `Body.listLabels()` (phase H, section 17) answers over the parts the package
has unmarshalled: it walks the main part's `contents` and the numbering part through the
package's resolver. The editor never unmarshals the main part it displays. It reads the tree
with `readContents()` (a private copy, so an unedited document saves its main part byte for
byte; ED-002 section 8 item 2) and projects that. Asked for the labels of that tree,
`listLabels()` answers nothing, since the part it would walk is not unmarshalled and the tree
it would need is not the part's. The editor therefore carries a copy of this package's story
walk (`packages/editor-model/src/labels.mts`: the same `NumberingState`, the same text-box
rule, over the private body's content, with the `Emulator` reading its definitions privately),
and a round-trip test guards that asking for labels costs no part its bytes. A copy of an
engine walk in the editor is the thing CLAUDE.md's boundary rule exists to prevent in the other
direction, and it will drift when the walk here changes.

**The change.** A labels function that takes the tree it walks:

```ts
// model/content/List.mts
export function listLabelsOf(body: Body): Map<wml.P, ListLabel>;                  // as now
export function listLabelsOver(content: readonly Element[], emulator: Emulator): Map<wml.P, ListLabel>;
// parts/wml
mainDocumentPart.listLabelsOver(content: readonly Element[]): Promise<Map<wml.P, ListLabel>>;
```

`listLabelsOver` is the walk `listLabelsOf` already does, with the story's content and the
emulator as parameters; `listLabelsOf(body)` becomes a call to it over `body.content`. The part
method obtains the emulator as `Body.listLabels()` does today (`numberingDefinitionsPart.getDefinitions()`,
which reads privately), so calling it over a `readContents()` tree unmarshals nothing. Keyed by
the `wml.P` object, as now: the caller that projected the tree holds those objects.

**Tests.** `listLabelsOver` over `readContents()` of a numbered fixture gives the same map as
`listLabels()` over the unmarshalled part, and afterwards no part reports `isUnmarshalled`
(the check the editor's `roundtrip.test.mts` makes today, moved to where the guarantee lives).
The editor deletes `labels.mts` when it consumes the release and the goldens are unaffected
(labels are recorded from the same emulator).

**Effort.** Half a day: the walk exists; this is a signature and a test.

**One semantic to state when it is built (core-ts session, 2026-09-24).** `listLabelsOf` shares a
single `NumberingState` across the stories it walks, in the story order (body first, then headers
and footers, notes, comments), because a footer's numbers continue the headers' - the story rule
of section 17. `listLabelsOver(content, emulator)` takes one story's content, so it necessarily
starts a fresh state and answers as **the first story**. For the editor's case that is exactly
right (the body is the first story, so the labels equal `listLabels()`'s for every body
paragraph), and the proposed test compares precisely that. But the signature must say it, or a
later caller will pass a header's content and get counters that restart. If cross-story
continuation over private reads is ever wanted, it needs the stories together -
`listLabelsOver(stories: readonly (readonly Element[])[], emulator)` or an explicit state
parameter - which is a bigger signature than this phase needs and should not be invented now.


### 18.1 Deferred, 2026-09-25: the requester no longer needs it

The editor session, which asked for this phase, withdrew the need a day later: its live labels are
computed over its **own** nodes, not over a tree of this package's objects - each paragraph gives
`{ pStyle, numPr }` from its attributes, and `Emulator.getNumber(pPr, state)` with one
`NumberingState` per story is the whole computation, which is what `labels.mts` already did. No
tree is involved, so a tree-taking `listLabelsOver` buys it nothing (ED-003 section 9 item 17; the
registry no longer lists this phase under the editor).

Deferred rather than withdrawn: the phase is still the right shape for the problem it named - a
caller holding a tree that no part has unmarshalled, which is what `readContents()` gives - and
section 18's design and the first-story semantic of section 6 stand as written. But nothing waits
on it now, and a proposed phase with no consumer reads like work someone is owed. Revive it when a
consumer appears, and re-read section 6's note before building it.

## 19. List definitions without a paragraph (`pkg.numbering`, 2026-09-25)

**Requested by** `plutext/docx4j-ts-editor` ED-003 section 9 item 16 (E2.c step C2), and built
because it is a decomposition rather than an addition.

**The problem.** `Paragraph.startNewList()` is Office JS's shape and is right for a caller that
holds a paragraph. An editor with a document model of its own holds a `w:numId` and writes
`w:numPr` itself; attaching, detaching and level changes are attribute transactions there, but
*starting* a list had to go through a paragraph of this package - export a tree, run the verb,
project the result back - a whole-body round trip for what is otherwise one attribute.

**And the paragraph was never needed.** `startNewList` used it for two things: reaching the body
to find or create the numbering part, and attaching at the end. The definition-building between
touches nothing paragraph-shaped. So:

- `pkg.numbering.newList({ bullet? }): Promise<string>` - the numbering part created with
  docx4j's default definitions where the document has none and unmarshalled where it has one, a
  `w:abstractNum` copied from docx4j's decimal or bullet set, a `w:num` naming it, and that
  `w:numId` returned. Nothing is attached.
- `pkg.numbering.restart(numId): string` - `List.restart()` without a `Body`: a `w:num` on the
  same `w:abstractNum` with a `w:startOverride` at level 0, and its `w:numId`. Synchronous, so
  the numbering part must have been read.

`startNewList` and `List.restart()` now call the same two helpers (`addListDefinition`,
`addRestartedNum`) and keep their Office JS shapes exactly; `ensureNumberingPart(body)` delegates
to an `ensureNumberingPartOf(pkg, main)` that the facade uses. So there is one implementation of
each, and the accidental dependency on a paragraph is gone rather than duplicated.

**Tests** (`test/lists.test.mjs`, 4): a definition built with no paragraph on a document that has
no numbering part, the part created, a second call giving a second definition, the bullet set
chosen, and **nothing attached** - then a paragraph the caller attaches itself numbering `1.`;
the same against a document that already has a numbering part, surviving a save and reload;
`restart` giving a `w:num` on the same abstract definition with the override, and the two lists
numbering `1. 2.` and `1.` independently; and what each verb says when there is no part or no
such `w:numId`.

## 20. `Range.hyperlink` (2026-09-25)

**Requested by** `plutext/docx4j-ts-editor` ED-003 section 5 (E2.c step C4), and built here rather
than there because an external hyperlink needs a **relationship**, which is this package's side of
the dividing rule with the objects package: a tree-only thing belongs there, anything touching
parts or relationships belongs here. Office JS has the shape, so there was none to invent.

`Range.hyperlink` is a string property, `address#location`: the address part becomes a
relationship of the range's part and the `r:id` of a `w:hyperlink`; the location part becomes its
`w:anchor`. So `"#heading"` is a link within this document and carries no relationship,
`"https://example.com"` an external one, and `"https://example.com/doc#section2"` both. Reading
gives `""` where the range is in no hyperlink, and setting `""` removes the hyperlinks the range
carries, keeping their runs where they are.

Setting wraps the range's runs in one `w:hyperlink`, splitting runs at the boundaries exactly as
`font` and `insertContentControl` already do - the same segment walk, the same one-run-holder
refusal, so a range spanning a tracked change or another hyperlink is refused rather than
silently mangled. `hyperlink` is now in `test/office-js-subset.ts`, so `Word.supported` reports
it and the subset's assignability keeps the shape honest (231 members).

**`w:history`** (2026-09-25, found by the editor session on its own holders, ED-003 section 11.8):
the setter writes `w:history` on the holder, which is what Word puts on every hyperlink it makes -
both fixtures carry it on every holder, external and internal - and what docx4j writes when it
builds one (`MainDocumentPart`, and its `HyperlinkTest` sample). Readers do not depend on it, but
a document holding one holder from each source should not differ over it. The value is `true`
where Word writes `1`: both are `ST_OnOff`, and this is how the package marshals every boolean -
a re-marshalled Word document turns its own `w:history="1"` into `"true"` as well, so this is the
existing lexical convention rather than anything introduced here.

**Tests** (`test/content.test.mjs`, 3): an external link over a *span* of a paragraph, with the
`w:hyperlink`, the `r:id`, the `TargetMode="External"` relationship and the text untouched, read
back after a save and reload, and `""` for a range outside the span; an anchor with no
relationship, an address and location together, and removal leaving the runs; and reading what
Word wrote, over `hyperlink_dupe.docx`.

## 21. XPath readiness is a property of the document, not of the global (2026-09-25)

**Found by** `plutext/docx4j-ts-editor` (ED-003 section 11.8), under vitest with the jsdom
environment, once `@docx4j/jsonix` 3.3.0's `node` export condition took effect.

**The defect.** `DefaultXPathEngine` decided once, at construction, whether a native evaluator was
available: `typeof document !== 'undefined' && typeof document.evaluate === 'function'`. Under
jsdom that is true, so `isReady` was true, so `ready()` returned early and the optional `xpath`
package was never loaded - while the XML itself was parsed by **xmldom**, which the runtime
resolves in Node. The evaluation path already decided per document (`nativeEvaluatorFor(context)`
looks at the context node's own document), so the two disagreed: the engine claimed readiness the
parsed tree could not honour. Neither a browser nor plain Node is affected, the parser and the
evaluator being the same DOM in both.

**The change.** `ready(context?: Node)` takes a node of a document it will be asked about, and
decides from **that** document rather than from the global; `pkg.customXmlParts.load()` passes one
of the documents it has just parsed, which is the moment the answer is knowable. With no argument
the old global test stands, so an existing caller is unaffected and the parameter is optional on
the `XPathEngine` interface (an implementation declaring `ready()` still satisfies it).

Where a select is reached with neither a usable native evaluator nor the module, the error now
says which of the two situations it is: a document the host DOM cannot read - naming the mixed
environment and the two fixes - rather than the generic "not ready yet", which was the misleading
half of the report.

**Not fixed by making `ready()` always load `xpath`**, which was the obvious alternative: that
would attempt a bare dynamic import in every browser and every add-in, where the `@vite-ignore`
that keeps the optional peer out of a bundle also keeps it from resolving - a swallowed failure on
the path that matters most, to serve the path that matters least. Deciding from the document costs
nothing anywhere.

**Test** (`test/customxml.test.mjs`): a global `document.evaluate` that throws, over an
xmldom-parsed tree - `isReady` true from the global, `ready(parsed)` loading the real engine and
the tree then readable, and the blind `ready()` failing with the message that names the cause.

## 22. Requests from the editor's E2.e (2026-09-25)

**Requested by** `plutext/docx4j-ts-editor` ED-003 section 11.15 (items 1 and 5) and its
`session.mts`. Neither gates anything there; each has a fallback in the editor that a release
carrying the change makes dead code.

1. **The shim's collections in its types.** *(Implemented 2026-09-27: `Shimmed<T>` in
   `src/office-js/shimmed.mts`, and `RequestContext.document` is `ShimmedDocument`. The check is a
   compile-only one in `test/nodenext/consumer.mts` - add-in code using `paragraphs.items`,
   `load('items/text')`, `getFirst()` and `getCount().value` - which is where a degraded type would
   show. `Collection<T>` was already exported from `./office-js`; what was missing was the mapped
   type that says every array the proxies hand out is one.)* `Word.run`'s proxies hand out arrays with `items`,
   `getFirst`, `getFirstOrNullObject`, `getLast`, `getCount` and the `load`, `track` and `untrack`
   no-ops (section 10), but `Document.body` is typed as the plain `Body`, whose `paragraphs` is
   `Paragraph[]`, so a type check of add-in code against `@docx4j/core-ts/office-js` rejects
   `paragraphs.items` and `paragraphs.load('items/text')`, which the shim accepts. The editor's
   console types the context through a mapped view (`Shimmed<T>`: arrays as `Collection<T>` with
   the no-ops, every object loadable, calls shimmed in turn, promises as they are). That type
   belongs here, exported from `office-js` as the type of `RequestContext.document` (or as a
   `ShimmedDocument` beside it), so that a Node user of `Word.run` and an add-in test get the
   same view; the editor then deletes its copy.
2. **`ensureStyles(ids)` on the package or the styles part.** *(Implemented 2026-09-27 as
   `pkg.styles.ensure(ids)`. The request's premise turned out to be exactly right and for a reason
   neither side had: docx4j's own `styles.xml` - which `DEFAULT_STYLES_XML` reproduces verbatim,
   generated - carries **nine definitions commented out**, the six note styles among them. So a
   created document has no `FootnoteText` although the file appears to contain one, and a
   `w:styleId="FootnoteText"` text search says it does. The nine are extracted with provenance into
   `spliceableStyles.mts`, which is where `ensure` looks after the defaults; `ensure` strips comments
   before its own byte-for-byte shortcut, since that shortcut would otherwise answer "nothing to do"
   for precisely the documents this exists for. After the review it refuses before it writes, falls
   back to a private read when that shortcut misses, and copies with the facade's `deepCopy`:
   section 31 findings 7, 12 and 15.)* Inserting a footnote needs
   `FootnoteText`, `FootnoteReference` and their linked character styles; `createPackage`'s
   defaults on 0.1.5 lack the six note styles (main carries them), and a document that has none
   needs them spliced in with what they are based on and linked to, the resolver refreshed. The
   editor does this itself (`EditorDocument.ensureStyles`, reading the defaults through a
   package `createPackage` makes, since the constant is not exported), with Word's definitions
   as a table when the defaults lack them. A `pkg.styles.ensure(ids)` here, over the same
   defaults, is the Apache-side home for it; the editor's copy goes when it ships.

## 23. The unmarshal is sixty per cent of the editor's open (2026-09-25)

**Reported by** `plutext/docx4j-ts-editor` ED-003 section 11.16 item 6, a figure, not a request
for a particular change. The editor's benchmark document (`ms-docx-250.docx`, 255 pages, 7,218
top-level blocks, 9,178 paragraphs; Microsoft's [MS-DOCX] doubled) opens in headless Chromium in
2.7 s to the view and 3.6 s to the first paint; of the 2.7 s, `MainDocumentPart.readContents()`
is 1.6 s, the projection to the editor's model 0.1 s, the Yjs load 0.2 s, the resolver, fonts and
numbering reads 0.1 s, the view's creation 0.5 s. In Node the same open is 1.4 s, most of it the
same unmarshal. ED-001's aspiration is two seconds for 400 pages; the editor's own phases are
under a second in all, so the unmarshal is where the gap is, and a worker on the editor's side
would move it off the main thread without shortening it. Whether the unmarshaller of a body of
this size can be faster (the mapping walk, the object construction per element, the PARENT
links) is this package's question; the editor's benchmark is the measure and is re-run per
sub-phase.

## 24. Requests from the editor's E3.a: identifiers chosen by the caller (2026-09-26)

**Requested by** `plutext/docx4j-ts-editor` ED-004 sections 3.4 and 10.1 (item 5). In a
co-editing room two sessions allocate from the same counters at once, so every identifier the
editor makes there is random rather than the next integer. Two engine calls choose their
identifiers themselves:

1. **`pkg.numbering.newList({ bullet, numId, abstractNumId })` and `restart(numId, { newNumId })`**
   taking the identifiers to use (checked unused, as `addExternalRelationship`'s proposed id is).
   The editor renumbers the elements these calls made before anything references them; that
   fallback goes when a release carries this.
2. **`customXmlParts.add(xml, { itemID, partName })`** taking the item id and the part name. No
   fallback in the editor: a new data part is refused in a room until a release carries it
   (editing an existing part works).

Outside a room the editor passes nothing and the calls behave as today.

*(Implemented 2026-09-27 as item 4 of section 30's release, `f027cee`; a chosen `numId` is from 1
and a refusal leaves the part as it was since the review, section 31 findings 4, 6, 9 and 11.)*

## 25. A request from the editor's E3.d: a new hyperlink styled as Word styles one (2026-09-26)

**Requested by** `plutext/docx4j-ts-editor` ED-004 section 10.8 item 8, found in the Word 2010
check of E3.d. `Range.hyperlink`'s setter wraps the range's runs in a `w:hyperlink` and adds the
relationship, but gives the runs no character style, so in Word the link looks like the text
around it (hovering and Ctrl+click still work). Word's Insert Hyperlink gives the runs the
`Hyperlink` character style, adding the style to the styles part when the document lacks it. In
the editor's Word-made fixtures that style is based on `DefaultParagraphFont`, with
`w:uiPriority` 99, `w:unhideWhenUsed` and a single underline, and its colour either a literal
`0000FF` (`tracked-changes.docx`, which also has `w:semiHidden`) or `w:themeColor="hyperlink"`
over a fallback value (`0000FF`, or `467886` from Microsoft 365).

The request: the setter gives each run it wraps `w:rStyle w:val="Hyperlink"` unless the run
already names a character style, and makes sure the styles part has the `Hyperlink` style, as
`pkg.styles.ensure` would (section 22 item 2). To be checked first against Word through Office
JS: whether `range.hyperlink = …` in Word applies the style (the setter should do what Word does
there, which is what the editor's `api` lines are held to). The editor's `range.hyperlink` command
changes with it; `api.test.mts` holds the two to the same output, so the editor waits for the
release that carries this rather than diverging.

*(Not implemented, and not in 0.2.0: nothing has been done beyond this text, and the check in Word
comes first. From 2026-09-26 the Status line said this section was implemented - `adce961`, which
revised only the paragraph above, was taken for the implementation, and the claim was carried
forward and dated rather than checked against `Range.mts` - until the editor tried it on the
installed 0.2.0 on 2026-09-27: `search('world')[0].hyperlink = 'https://example.com/'` leaves the
wrapped run without `w:rStyle w:val="Hyperlink"`. Scheduling it is Jason's call; the editor has
no workaround meanwhile and will follow whatever the setter does.)*

*(Scheduled by Jason 2026-09-27, for 0.2.1. Step 1 is the check in Word: `test/README.md` check 15,
a Script Lab snippet that answers every question the implementation turns on in one run - whether
Word styles the wrapped runs, what it does to a run that already names a character style and to
direct formatting, whether an internal link is styled too, whether removing a link removes the
style - and records the XML Word writes, the style definition included. docx4j's default styles,
which `createPackage` writes and `pkg.styles.ensure` splices from, already carry a `Hyperlink`
definition that matches the editor's Word-made fixtures: based on `DefaultParagraphFont`, colour
`0000FF` with `w:themeColor="hyperlink"`, a single underline, `w:uiPriority` 99 and
`w:unhideWhenUsed`.)*

**Implemented 2026-09-28, for 0.2.1, from check 15's answers** (Word 16.0.20326.20158 on Windows):

| Case | What Word did |
|---|---|
| A, an external link over plain text | `w:rStyle w:val="Hyperlink"` on the wrapped run |
| B, an internal `#_top` link | the same: the style does not depend on the kind of link |
| C, a run that already had `Strong` | `Strong` **replaced** by `Hyperlink` |
| D, a bold, red run | `Hyperlink` added, `w:b` kept, `w:color` **removed** |
| E, a link set and then removed with `""` | the run left with no `w:rPr`: the style goes with the link |

The style definition Word wrote is docx4j's default one but for the fallback colour value
(`0563C1` against `0000FF`, both under `w:themeColor="hyperlink"`), so the default is what is
spliced in. Two things differ from the request above, both because Word does otherwise: a run's own
character style is replaced rather than kept (C), and the direct colour goes (D). **Not measured:**
what Word does to direct formatting other than bold and colour (an underline, a highlight, a size);
the setter keeps all of it, which is right for bold and unknown for the rest.

The setter now gives each run it wraps the style and drops its `w:color` (`applyRunOptions`,
`{ style: 'Hyperlink', color: '' }`), and a link removed takes `Hyperlink` off its runs and an
emptied `w:rPr` with it. Under change tracking the restyle is a formatting revision, `w:rPrChange`,
as a `font` write is. The definition cannot be ensured by a synchronous setter, so the setter asks
the package (`requireStyles`) and `saveTo` runs `styles.ensure` - the device `trackingPending`
already uses for the settings part; a document that has the style keeps its styles part byte for
byte, and a clone carries the request. `test/content.test.mjs` holds all five cases to the paragraph
XML Word wrote, less `w:rsid*`, the `w14` ids and the relationship id.

**A link over part of an existing link, as Word does it (2026-09-28).** The editor found, by reading
both sides, that the setter unwrapped the whole link its range touched and wrapped only the range,
while the editor linked the range and left the rest of the old link linked; neither was known to be
Word's. Check 16's cases F to H asked Word (16.0.20326.20158):

| Case | Steps | Word |
|---|---|---|
| F | link "alpha beta", then "beta gamma" | **one** link, to the second address, over "alpha beta gamma" |
| G | link "alpha beta gamma", then "beta" | "alpha " and " gamma" unlinked and unstyled, "beta" linked alone |
| H | link "alpha beta gamma", then `""` on "beta" | no link left at all, and no style |

So a range that crosses a link's edge takes the whole of that link into the new one, and a range
inside a link replaces it with a link over the range alone; removing from part of a link removes
all of it. The setter already did G and H; it now does F, extending the range over any link it
touches but does not lie within (released in 0.2.2). The editor differs on F and G and follows.
Word also writes F's linked text as one run where the setter left two with the same properties; at
the editor's request (its api.test tolerated it as `RUNS_MERGED`) the setter now merges a new link's
adjacent text-only runs whose properties are identical (2026-09-28, unreleased), so all three cases
are held to Word's XML.

**Open: a link set at a caret (2026-09-28).** The editor found, reading both sides, that with an
empty range inside a link the setter removes that link and inserts an empty `w:hyperlink` at the
caret, where the editor's dialog re-targets the whole link, as Word's Edit Hyperlink does; at a caret
in plain text the setter's empty `w:hyperlink` is as doubtful. What Office JS does on an empty range
is not known, so `test/README.md` check 19 asks it (a caret inside a link, in plain text, just after
a link, and `""` inside one). Scheduled by Jason with the run merge above; not to be released yet.

*(Check 19, run 2026-09-28 in Word 16.0.20326.20158: **Office JS refuses it.** `range.hyperlink = ...`
on an empty range threw `GeneralException` in all four cases, `""` included, and changed nothing; so
neither the setter's old behaviour nor the editor's re-targeting is Office JS's. The setter now
refuses an empty range the same way, before it changes anything, with an error whose `code` is
`GeneralException`, as add-in code would branch on. Reading at a caret gave the link it lies in, and
a caret just after a link reads that link (case K), so the getter counts a link's end as in it; the
start edge was not measured and stays in. Implemented 2026-09-28, unreleased.)*

**A defect found on the way, in the same setter (section 20, since 0.1.x):** the setter unwrapped
**every** hyperlink of the paragraph, not the ones its range touched, so linking one word unlinked
the others, and `hyperlink = ''` on unlinked text removed links elsewhere in the paragraph. Office
JS removes the hyperlinks in the range. Removal now takes only the links whose text the range
overlaps - for an empty range, the link it lies in - and the getter reads the first such link, where
for an empty range it had read the paragraph's first link wherever the range was.

## 26. A request from the editor's E4.a: regular expressions in `SearchOptions` (2026-09-27)

**Requested by** `plutext/docx4j-ts-editor` ED-005 section 3.2 (E4.a, find and replace, planned
2026-09-27). The editor's find bar offers a regular-expression mode beside Word's wildcards, and
its matcher is this package's `searchPattern` (so that a hit the user sees is a hit `body.search`
returns, which an agreement suite checks over every fixture). The request:

1. **`matchRegExp?: boolean` in `SearchOptions`**: the search text is an ECMAScript regular
   expression, compiled with the `u` flag, `i` unless `matchCase`, and never `m` or `s` (a match
   stays inside a paragraph, as every other search here does). `matchWholeWord` wraps it in the
   same word-boundary test the plain form uses; `matchWildcards` together with `matchRegExp` is an
   error. `searchPattern`, `findAll`, `search` and `replaceText` all honour it.
2. **`$1` to `$9`, `$&` and `$$` in `replaceText`'s replacement** when `matchRegExp` is set
   (JavaScript's `String.prototype.replace` rules), and Word's `\1` to `\9` when `matchWildcards`
   is (Word's wildcard replacement syntax), each group taken from the match within the paragraph's
   text. The replacement keeps the formatting of the match's first character, as today.

An extension beyond Office JS, as `replaceText` is (`Word.SearchOptions` has no such member), so it
stays out of `Word.supported`. The editor builds the expression itself until a release carries
this, with no `api` line for its regular-expression commands; the fallback goes when the release
comes, and the agreement suite gains regular-expression queries then.

**Reviewed 2026-09-27** (not scheduled then; scheduled the same day as item 7 of section 30's
release and implemented in `00a7376`, with Word's wildcard grouping, which had never been; the
range's `replaceText` was missed and fixed after the review, section 31 findings 8 and 14). The
request fits `searchPattern`, which already compiles a `RegExp`, so `matchRegExp` is one more branch
where `source = text`. Three things it does not say, each of which would be a defect if the branch
were written from the request alone:

1. **`findAll` has to grow, and it is exported.** It returns `[start, end][]`
   (`src/model/content/search.mts`), which throws the groups away, so `$1` has nothing to read.
   Either it returns the matches, or a sibling does and `findAll` keeps its shape for the callers
   that only want spans. Decide which when scheduling: the first is a breaking change to a public
   export, the second is two functions where one would do.
2. **The `u` flag must not reach the other two branches.** Under `u` several escapes that are
   merely redundant become syntax errors, and the wildcard branch writes some: the `[...]` class it
   builds doubles backslashes, and `escapeRegExp` escapes `-`. So `u` goes on the `matchRegExp`
   branch only - which is what the request says, and is worth saying in the code too, because
   "compile with `u`" invites a reader to move it to the one `new RegExp` at the end.
3. **`matchWholeWord` must wrap a user expression in `(?:...)`.** The present wrapper is
   `(?<![\w])${source}(?![\w])`, which is safe only because the plain and wildcard branches can
   never produce a top-level alternation. A user's `cat|dog` becomes
   `(?<![\w])cat|dog(?![\w])` - two alternatives, one with each guard - and matches `dog` in
   `dogma`. A non-capturing group fixes it and does not shift the group numbers `$1` refers to.

## 27. A request from the editor's E4.b: setting a part's XML strictly (2026-09-27)

**Requested by** `plutext/docx4j-ts-editor` ED-005 section 4 (E4.b, the Developer perspective's
parts panel made editable, planned 2026-09-27): a person edits a part's XML (styles, numbering,
settings, theme) and applies it through `XmlPart.setXml`. Measured on 0.1.5 against the styles
part of the editor's `comments-two.docx`, `setXml` then `getContents()` then `getXml()`:

| Edit | Result |
|---|---|
| An element the schema does not have in that place (`<w:bogus/>` after `w:docDefaults`) | dropped silently |
| An attribute the schema does not have (`w:bogus="1"` on `w:docDefaults`) | dropped silently |
| An element in a namespace the object model does not know, not declared ignorable | dropped silently |
| A `w:p` inside `w:styles` | kept |
| An attribute value of the wrong type (`w:sz w:val="big"`) | throws `Argument [NaN] must be an integer, but it is not a number.`, with no location |
| Malformed XML | throws at parse, with xmldom's message |

A silent drop is right for a file from elsewhere (it is what Word's own lax reading does, and
the MCE preprocessor already removes what is declared ignorable), and wrong for an edit a person
just typed: the editor cannot tell them that what they wrote will not be saved. The request:

1. **`XmlPart.validateXml(xml): Promise<XmlProblem[]>`**, or a `{ strict: true }` option on
   `setXml` that refuses with the same list: each problem the element or attribute, its path from
   the root (`/w:styles/w:bogus[1]`), and a line and column where the parser gives them, for
   unexpected elements, unexpected attributes, values of the wrong type (the error above, located),
   and parse errors. Content in namespaces the document declares ignorable is not a problem
   (the MCE rules decide it, as on load).
2. **The hook it needs below this package**: `@docx4j/jsonix` 3.3.0 skips an unexpected element
   at `jsonix-factory.js` line 2383 under the comment `// TODO optionally report a validation
   error that the element is not expected`, and ignores unknown attributes likewise; a callback
   on the unmarshalling context (element or attribute name, the input's position), passed
   through `@docx4j/generated-objects-ts`'s `unmarshalNode`, is enough. Where that request goes
   (jsonix, objects-ts) is this repository's call.

Until a release carries it, the editor checks an edit by unmarshalling and marshalling it back and
comparing the element and attribute sets, which finds the drops but not their line numbers.

**Reviewed 2026-09-27** (not scheduled then; the located error alone was item 9 of section 30's
release, `7c90cbd`, recorded below; the strict `setXml` is not in it). The measurements reproduce, and the jsonix site is the one
named. Two findings change the shape of the request, both in the editor's favour:

1. **The line numbers are already there, and most of this needs no runtime change at all.** In Node
   the DOM is parsed by xmldom, which attaches `lineNumber` and `columnNumber` to every element node
   (checked: `parseXml('<a>\n  <b/>\n</a>')` gives `b.lineNumber === 2`, `columnNumber === 3`). So
   the editor's own fallback - unmarshal, marshal back, compare the sets - can locate every drop it
   finds by looking the path up in the *original* DOM and reading the line off it, today, against
   0.1.5. That covers the first three rows of the table, which are the rows that matter, and it is
   worth doing in the editor now rather than waiting. **The caveat to write into whatever ships
   here:** a browser's `DOMParser` attaches nothing, so locations are Node-only unless the caller
   supplies them; `validateXml` must degrade to path-only rather than pretend.

   **Unless the consumer supplies the parser, which it can already** (added 2026-09-27, after the
   editor said its browser check would parse the pane's text with `@xmldom/xmldom` itself while
   `parseXml` used the native `DOMParser`). `Jsonix.DOM.use(implementation)` - exported from this
   package's facade, jsonix-CR-005 section 7.5 - takes a module with `DOMParser` and friends and is
   consulted before the browser globals, so one call at startup with the xmldom the consumer already
   loads makes `parseXml` yield `lineNumber` in a browser too (checked: `DOM.use` then `parseXml`
   gives `lineNumber` 2 for the element on line 2). That also removes the worse half of the
   two-parser arrangement, which is not the missing line numbers but the **disagreement**: a check
   parsed by xmldom and an apply parsed by the native `DOMParser` can differ on malformed or
   edge-case input, so a person can be told their edit is clean and then have `setXml` throw, or the
   reverse. Two costs to weigh before recommending it: xmldom is slower than the native parser on
   every part, not only the one being validated, and it is laxer, so accepting input the browser
   would have rejected becomes the behaviour of the whole application. `DOM.use` is global and takes
   effect from the call, so a consumer that loads xmldom in a lazy chunk switches parser mid-session
   unless it calls at startup.

   **The editor took a third way, and it is the one to follow here** (ED-005 section 4.3, editor
   `8313288`, 2026-09-27; `DOM.use` at startup recorded there as considered and refused, because
   section 23 puts the unmarshal at sixty per cent of its open and routing every part through the
   slower parser would spend that). Split the two jobs instead of choosing one parser for both:
   **the verdict comes from `parseXml` and the unmarshal, the parser `setXml` itself will use**, so
   the check's answer is the apply's answer by construction; **xmldom is asked only for a location**,
   for a problem already found, and only where the engine's parser has not already supplied one -
   which in Node is never, `parseXml` being xmldom there, so the second parse is a browser-only cost
   over one part's text. No global switch, no disagreement about what is wrong, and nothing slower on
   the path that opens a document. A `validateXml` here should be built the same way.

   One rider if it is: a location read from a second parse is **advisory**. The path is derived from
   the engine's DOM and looked up in xmldom's, and where the two parsers differ a positional
   predicate (`/w:styles/w:style[7]`) can land on a different element rather than on none - so a
   mismatch has to degrade to the path, as a failure to place it already does. Report the line only
   when the element found there answers to the same name; otherwise give the path and say nothing
   about the line.
2. **The remaining case is the typed value, and that one does want jsonix.** A wrong value throws
   from `Jsonix.Util.Ensure.ensureInteger` (`jsonix-factory.js` line 843) with only the value in the
   message, and the throw abandons the unmarshal, so no diff can locate it afterwards. The fix is
   cheap and is in jsonix's hands: `Jsonix.XML.Input` carries `node`, the current DOM node
   (line 1181), so the unmarshaller always knows where it is and xmldom has already put the line on
   that node. Either a callback as the request asks, or - simpler, and it helps every consumer
   rather than only a validating one - jsonix naming the element or attribute and its line in the
   error it already throws.

So the jsonix CR is one CR with two parts, the other being CR-006 section 4's marshalling hook in
the same file: report the skipped element or attribute at line 2383 with `input.node`, and put the
location into the type-conversion errors.

**Item 9 of the E4 release, done 2026-09-27: the located error alone.** A part that cannot be
unmarshalled throws `PartUnmarshalException`, whose message is
`/word/styles.xml: w:sz/@w:val (line 7): Argument [NaN] must be an integer`, with `partName`,
`location`, `line` and `column` as fields and the runtime's error as `cause`. The runtime says what
and where; only the part was missing, and it is the first thing a person editing a part's XML needs.
`line` is undefined wherever the parser supplies no position, which is every browser, so a consumer
must not require it. `validateXml` itself is not in this release - the editor's split design covers
the rest, and the two firing conditions above are what it has to be written around.

**Filed 2026-09-27 as `plutext/jsonix`
jsonix-CR-006** ("Report what unmarshalling drops, and record what marshalling writes"), prototyped
against 3.3.0 first: four lines, and the report carries line 4 column 3 for a bogus element, since
`Jsonix.XML.Input.node` is the current DOM node and xmldom has already put the position on it.
Meanwhile
`validateXml` here is mostly a diff over two DOMs and a lookup, which is implementable before any
jsonix release and only gets *better* when one lands.

**jsonix-CR-006 is implemented (3.4.0, jsonix `fc44f0c`, unreleased) and verified here against the
checkout** (2026-09-27, the convention jsonix-CR-004 and CR-005 followed before their release).
Three amendments the jsonix session found by testing, all of them corrections to the request rather
than to the design, and one of them to a claim of ours: `xsi:type` **is** iterated by the attribute
loop, so it is excluded when `supportXsiType` is on (this section's review note had said the
unmarshaller consumes it first - it reads the value but leaves the attribute); an `anyAttribute`
wildcard keeps unknown attributes, so the attribute callback is silent for such a class, the twin of
the `anyElement` property the marshalling side already had; and a derived type's marshal enters
`ClassInfo.marshal` once per inheritance level, so the element callback is deduplicated per output
element and reports at the most derived level. The surface is
`createUnmarshaller(options)` / `createMarshaller(options)` over a `deriveContext`, which also makes
`parentPointers`, `supportXsiType` and `namespacePrefixes` per-call - the pattern the objects facade
had been applying by hand.

What the verification here established, beyond the suite being green (514 tests, typecheck clean,
181 parity assertions):

- **Nothing it writes changes.** Every XML part of every fixture that a load re-marshals - 447 parts
  over 51 fixtures - hashes byte-identically under 3.3.0 and 3.4.0. That is the claim worth checking
  rather than assuming, because amendment 3's deduplication touches the marshal path itself.
- **All three of the table's drop cases report on a real `styles.xml`**, not only on a toy mapping:
  over `comments-two.docx` with the four edits applied, `w:bogusAttr` on `w:docDefaults`, `w:bogus`
  and `zz:alien` each arrive with the class info that did not expect them
  (`org_docx4j_wml.DocDefaults`, `org_docx4j_wml.Styles`) and a line and column. The wrongly typed
  value throws
  `w:sz/@{...}val (line 1): Argument [NaN] must be an integer, but it is not a number.`, located,
  with `attributeName` and `node` on the error.
- **One thing shapes `validateXml` and is not jsonix's to fix: a typed-value error aborts the
  unmarshal.** With all four edits in place only the problems *before* the bad value are reported,
  and the rest of the part is never read. So a `validateXml` that promises a complete list cannot be
  one pass: it reports the drops from a pass that succeeds and the first typed-value error from one
  that does not, or it re-runs after each throw. Whichever is chosen, the contract must say that the
  list is complete for drops and first-only for type errors, because a person told "one problem" who
  then finds three on the next attempt is worse served than one told "at least one".

**3.4.0 is published** (2026-09-27, npm, trusted publisher with provenance, tag `3.4.0` at the
amended commit). The lockfile here moves to it - objects 0.2.0's `^3.2.1` admits it, so no range
changes - verified against the **published** artifact and not only the checkout: 514 tests, typecheck
clean, the 447-part hash set identical to 3.3.0's, and the located error unchanged on the real part.

**Two firing conditions a `validateXml` has to be written around**, both measured here, and jsonix
records them in its own `CLAUDE.md` as a contract:

1. **A typed-value error aborts the unmarshal** (above): the list is complete for drops and
   first-only for type errors.
2. **An unexpected child of an attributes-only class is not reported; it throws.** Measured:
   `<w:bogus/>` inside `w:styles` reports through `onUnexpectedElement` and the part still
   unmarshals, while the same element inside `w:sz` (`CT_HpsMeasure`, attributes only) throws
   `w:bogus (line 1): Illegal state: must be END_ELEMENT.` and reports nothing. So `validateXml`
   cannot be "collect the callbacks": it has to collect the callbacks **and** translate a located
   throw into the same `XmlProblem` shape, or a person editing `w:sz` gets an exception where the
   same mistake one element up gets a tidy message.

   The throw is located **when the class is nested**, the enclosing `unmarshalProperty` being what
   applies `locateError`, and **unlocated when that class is the document's root element**. Measured
   both ways on `Relationship`, which is attributes-only and a registered root:
   nested under `Relationships` it throws `bogus (line 3): Illegal state: must be END_ELEMENT.`
   with `jsonixLocated`, and as the root it throws the bare `Illegal state: must be END_ELEMENT.`
   with nothing. For this package the root case is unreachable in practice - every `XmlPart` root is
   an element-bearing type (`w:document`, `w:styles`, `w:settings`, `x14:slicers`, ...) - so
   `validateXml` will see the located form; but the fallback for a bare message has to exist rather
   than be assumed away, and it can name the part and say the position is unknown.

The facade half is objects CR-007, "Per-call runtime options on the facade, and what unmarshalling
dropped", **released in objects 0.3.0 and taken here the same day**. It puts the options on
all four entry points, `unmarshalString` and `marshalString` included; its section 6 is a rule this
package asked for - **no callback is ever wired by default** - because `tracking.mts`'s
`recordPPrChange` copies a `w:pPr` as a `PPrBase` *for* the drop, so a default callback would report
three intentional losses on every tracked property change.

**The re-verification when 3.4.0 was amended.** The jsonix session folded a cosmetic fix into the
same commit and moved the tag, so the bytes verified above were no longer the bytes to be released.
Re-verified rather than taken on trust: the pre-amend commit was still in its reflog, so the diff
could be read directly (`git diff fc44f0c 2e3bcc8`) and is seven lines in
`ClassInfo.locateError`'s message, resolving the attribute's prefix through `node.lookupPrefix`; the
suite, the typecheck and the 447-part hash set were then run again and are unchanged, and the real
case now reads `w:sz/@w:val (line 1): ...` instead of spelling the namespace URI. An amended commit
is the one case where "only X changed" has to be checked rather than believed, because the artifact
that was verified no longer exists under that name.

## 28. Requests from the editor's E4.c (2026-09-27): tracking for one call, revision ids and dates, comment options

**Requested by** `plutext/docx4j-ts-editor` ED-005 sections 5.4, 5.7, 7.4 and 8.5, relayed
2026-09-27 with Jason's intent that they be in the next release if they fit. Each removes a
workaround the editor would otherwise ship. Filed here with the design settled against the code,
since each has a decision in it that the request leaves open.

### 28.1 `pkg.withTracking(markup, fn)`: tracking for one call

*(Implemented 2026-09-27 as item 3 of section 30's release, `573fd28`: asynchronous only, since it
awaits the seed of 28.2. Reissued ids, overlapping calls and a re-read per call fixed after the
review, section 31 findings 1 to 3.)*

The editor's agent must record its own edits as revisions without changing the document's setting:
a room's `w:trackRevisions` belongs to the document, not to one caller. The request is a scoped
form, restoring afterwards, that **must not** write `w:trackRevisions`, create a settings part, set
`trackingPending`, or disturb the cached `trackingMode`.

The pieces are already separate, which is what makes this small. `changeTrackingMode`'s setter
writes three things - the cached `trackingMode`, the settings part when it is unmarshalled, and
`trackingPending` when it is not (`WordprocessingMLPackage` lines 314 to 319) - and the *reader*
every mutation consults is the getter. So the shape is a fourth field the getter honours first and
the setter never touches:

```ts
withTracking<T>(markup: { author: Author; date?: Date }, fn: () => T): T;
withTracking<T>(markup: { author: Author; date?: Date }, fn: () => Promise<T>): Promise<T>;
```

setting an override, `author` and `trackedChangeDate`, running `fn`, and restoring all three in a
`finally`. Three things the implementation must get right, each a way to leak:

1. **The getter must not cache the override.** It currently memoises into `trackingMode`
   (`this.trackingMode = modeOf(...)`), so an override that went through that field would outlive
   the call. It has to be read before, and returned without storing.
2. **`save()` must not be tempted.** It does `if (this.trackingPending) await
   setChangeTrackingMode(...)`, so the override must leave `trackingPending` alone - which follows
   from not going through the setter, and is worth a test rather than a comment.
3. **Restoring must be exact for the "never set" case.** `trackingMode` is `undefined` until
   something reads or writes it; restoring must put `undefined` back, not `'Off'`, or the next read
   stops consulting the settings part.

The async overload matters: the agent's run is asynchronous, and a `finally` after an `await` is
the only way the restore survives a rejection.

### 28.2 Revision ids over every part, and dates to the minute

*(Implemented 2026-09-27 as items 1 and 2 of section 30's release, `401ff59` and `b541bec`, Phase D's
device as recommended below; the counter moved from the tracker to the package after the review,
section 31 finding 1.)*

Two defects rather than features, and the first is a correctness bug worth fixing whatever else
lands.

**The id counter reads only unmarshalled parts.** `RevisionMarkup.nextId` walks
`host.markupRoots()` and takes one above the highest `w:id` it finds among the `MARKUP_TYPES`
(`tracking.mts` lines 94 to 107), and its own comment says "the parts already unmarshalled". So a
revision in a footnote, endnote, header or comment part nobody has read does not raise the counter,
and the next id collides with it. Word tolerates duplicate annotation ids unevenly and the editor's
own pairing of `w:moveFrom` to `w:moveTo` by id would break outright. The fix is to unmarshal every
WordprocessingML part that can hold revision markup before seeding the counter, which makes the
first `nextId()` await-ing - or to seed it from the source bytes without unmarshalling, the device
CR-001 Phase D used for font discovery (`readContents`), which keeps `nextId` synchronous and does
not cost those parts their byte-for-byte round trip. **Phase D's device is the one to use**: the
content API's setters are synchronous, and making id allocation async would reach every caller.

**Dates should be written to the minute.** `markup()` writes
`calendarOf(host.trackedChangeDate ?? new Date())`, seconds and all. Word writes seconds zero, and
the consequence for the editor is not cosmetic: typing and an agent run split into one change per
second instead of grouping, because Word groups adjacent revisions by author and timestamp. Truncate
in `calendarOf`, or where the default `new Date()` is taken - the latter, so that a caller who sets
`trackedChangeDate` deliberately gets what they asked for.

### 28.3 `insertComment` and `reply` taking author, initials, date and id, and rich content

*(Implemented 2026-09-27 as item 6 of section 30's release, `a572656`; empty content is refused
before the markers are placed since the review, section 31 finding 5.)*

`Range.insertComment(text)` and `Comment.reply(text)` take a string and use the package author and
the current date. In a co-editing room the author is the peer who made the comment and the date is
when they made it, so the editor would write both onto the element after the call - which works and
is exactly the kind of thing that should not be in a consumer.

```ts
insertComment(content: string | Element[], options?: CommentOptions): Promise<Comment>;
reply(content: string | Element[], options?: CommentOptions): Promise<Comment>;
interface CommentOptions { author?: Author; date?: Date; id?: number; }
```

`id` is **checked unused** - across the comments part, and against the extended and extensible
parts, since a `w:comment` id is referenced from `w15:commentEx` and from the markers in the
document - and a clash throws rather than silently renumbering: a caller who names an id is
asserting something about a room's state, and a renumber would break the peer that named it.
`content` as `Element[]` accepts the paragraphs a rich comment is edited as; a string keeps the
present single-paragraph behaviour.

### 28.4 Regular expressions

Section 26, unchanged, with the three amendments its review note records. It is the one Tier 1 item
already filed.

## 29. Two answers for the editor's E4.c, and a defect one of them found (2026-09-27)

**Asked by** `plutext/docx4j-ts-editor`, wanting them settled before writing E4.c rather than
discovering them in it. Both measured, not reasoned.

**Does `search` ever match across a paragraph boundary? No.** `Body.search` is
`paragraphs.flatMap((p) => p.search(...))` (`Body.mts` line 310) and a paragraph's search runs
`findAll` over that paragraph's own `text`, so a pattern cannot see past it. Measured on two
paragraphs `one two` and `three four`: `search('two three')` returns 0 hits and `search('two')`
returns 1. The same holds for `Range.search`, which searches within the range's paragraph. This is
deliberate and matches Office JS, and section 26's `matchRegExp` will not change it - which is why
that section forbids the `m` and `s` flags.

**Does accepting or rejecting one half of a move resolve both? No, and that is a defect.** The two
halves are independent tracked changes and nothing pairs them: `accept()` and `reject()` switch on
`t.revision` alone (`TrackedChange.mts` lines 113 and 141), and **nothing in `src/` reads
`w:moveFrom`'s or `w:moveTo`'s `w:name`, or handles `w:moveFromRangeStart` and
`w:moveToRangeStart` at all**. So accepting a `w:moveTo` unwraps that half and leaves the
`w:moveFrom` a live revision; the *text* reads correctly either way, because the accepted view
already skips `w:moveFrom` content (`tree.mts` line 75), but the markup is left as half a move, and
the range-start and range-end markers Word writes around both halves are neither paired nor removed.

Three things follow, and the first is the answer the editor needed:

1. **Until this is fixed, a caller must accept or reject both halves itself**, matching them on
   `w:name`. `TrackedChange` exposes `element`, so this is possible from outside, which is why this
   is a defect to schedule rather than a blocker.
2. **The fix is not just pairing the two halves.** Word's move is four elements plus two runs
   containers: `w:moveFromRangeStart` / `w:moveFromRangeEnd` and the `w:moveTo` pair, all carrying
   the same `w:name`. Accepting a move means resolving both halves *and* dropping all four markers;
   rejecting it means putting the content back at the `w:moveFrom` and removing the destination.
   Doing half of that leaves a document Word will offer to repair, which is worse than today's
   honest half-move.
3. **`getTrackedChanges()` should probably present a move as one change**, not two, since Office JS
   has no notion of half a move and a UI that lists two entries for one user action is wrong. That
   is a bigger change than the accept fix and wants its own decision.

Not scheduled. Recorded here rather than left in a message because the answer "no" is the kind of
thing a consumer builds on, and the defect behind it would otherwise be found by whoever first
accepts a move in the editor.

*(Scheduled by Jason 2026-09-28, with section 32 item 1's grapheme filter beside it. Step 1 is a
check in Word, `test/README.md` check 16, on a copy of the editor's Word-made
`fixtures/revisions/revisions-word15.docx`, whose section 3 is a move: how Office JS lists a move,
and what accepting or rejecting either half, or all, does to both halves and the four markers.
One correction to the text above, from that fixture: Word writes `w:name` on the range starts,
`w:moveFromRangeStart` and `w:moveToRangeStart`, and **not** on `w:moveFrom` or `w:moveTo`, so the
halves pair through their range markers, the content of a half lying between its range start and
end. The empty `w:moveFrom` and `w:moveTo` in `w:pPr/w:rPr` are the moved paragraph's mark.)*

*(Check 16, run 2026-09-28: the move half did not answer. Over the fixture Office JS listed one
tracked change, a `Formatted` one whose text is the whole document - the fixture's `w:sectPrChange`
(the page margins, a section-properties revision spanning the only section) - and none of the other
23; the snippet accepted it as the change holding the moved text, and every `getTrackedChanges`
after that threw `GeneralException`. `insertOoxml` did bring the move back intact between scenarios.
So check 17 asks again in a blank document holding the move alone, inserted from the XML check 16
recorded; this package loads that package and lists the move as the two unrelated changes this
section describes.)*

*(Check 17, run 2026-09-28: **Office JS cannot list a move** in Word 16.0.20326.20158. The move went
in intact every time, and the first `body.getTrackedChanges()` threw `GeneralException` before
anything was accepted or rejected; with check 16, where it listed only the revision before the move
and threw once past it, that is the answer. There is therefore no Office JS behaviour to hold
`TrackedChange.accept` / `reject` to for a move - the engine already does better than the host by
not throwing - and what the fix should do is asked of Word's Review tab by hand, check 18: each
scenario on a fresh copy of the fixture, saved, and compared with section 3.)*

**Implemented 2026-09-28 (unreleased), from check 18.** Word's answer, the same from either half:

| Action | Word | The paragraph |
|---|---|---|
| Accept, from the destination or the source | the whole move accepted | at its destination only; the source paragraph gone with its mark |
| Reject, from the destination or the source | the whole move rejected | back at its source; the destination paragraph gone with its mark |
| Accept all, reject all | the same to the move | as above |

All eight move elements go every time - both halves, both paragraph marks, the four range markers -
and nothing outside the move changes. `TrackedChange.accept()` and `reject()` on a run-level half now
do exactly that: the half finds its move from where it stands (the range start of its side open
there, whose `w:name` the other side's range start shares), and the whole move is resolved - the
markers removed first, since a range end between two paragraphs would stop a paragraph join; the
halves unwrapped or removed; the paragraph marks last, last first, a moved paragraph emptied by the
resolution removed outright, one with other content joined as a deleted or inserted mark is. A half
in no named range - markup without range markers - is treated on its own, as before; a half the
other one already resolved does nothing, so `acceptAll` and `rejectAll` need no change.

Item 3 above, whether `getTrackedChanges()` should present a move as one change, is decided **no,
for now**: Office JS offers no listing to be held to (it throws), Word's Review tab acts on a move
from either half, and each half listed now resolves the whole move, so keeping the two entries
changes no count a caller relies on. The moved paragraph's own mark (`w:pPr/w:rPr/w:moveFrom` or
`w:moveTo`) is still not listed as a change of its own; it goes with its move.

`tracking.test.mjs` holds all six to Word's saved files: section 3 block for block (element,
paragraph properties, text, move markup left), 24 changes down to 22 for one action with the rest of
the document the same in both views, and for accept all and reject all every one of the document's
69 paragraphs reading as in Word's - its other 22 revisions of every kind included.

**Asked next: a move edited, moved again, or missing a part (2026-09-28).** The editor's tracker
(its E4.c step C3) writes a plain `w:ins` or `w:del` beside moved text and never a `w:moveTo` of its
own, and asked, with Jason, what Word does instead of guessing: text typed inside a move (at its
edges, as its author and as another, and in the source), moved text deleted (in part, whole, and in
the source), a move moved again, a phrase moved within a paragraph, and a half without its partner
or its range markers - each with accept and reject afterwards. `test/README.md` check 20 is that
list, by hand as check 18 was; its last three cases open inputs made from the fixture by
`scripts/make-check20-inputs.mjs`. Rejecting an edited move (case 01) brought up Word's "Tracked
Moves Conflict Dialog" - keep the original location's text, the default, or the edited new
location's - so text typed inside moved text is part of the move to Word, and each such step is
saved both ways.

*(Check 20, run 2026-09-28, Word 16.0.20326.20158, 39 files in `test/fixtures/revisions/check20/`.)*

| Case | What Word wrote | Accept the move | Reject the move (default) |
|---|---|---|---|
| Typed inside the destination (01 as A, 02 as B) | the `w:moveTo` split around a plain `w:ins` by the typist, inside the range | the move accepted; the `w:ins` left pending | the dialog; everything in the destination range gone, typed text included ("keep new": the edited paragraph at the source, its `w:ins` pending) |
| Typed at the destination's start (03) | a `w:ins` **before** `w:moveToRangeStart`, outside the range | the move accepted; the `w:ins` pending | no dialog; the move rejected; the `w:ins`, outside the range, kept and joined to the next paragraph |
| Typed at its end (04) | a `w:ins` after the `w:moveTo`, inside the range (the range ends between paragraphs) | the `w:ins` pending | as 01 |
| Typed in the source (05) | the `w:moveFrom` split around a `w:ins`, inside the source range | - | - |
| Part of the destination deleted (06 as A, 07 as B) | a `w:del` **nested inside** the `w:moveTo` | the `w:del` left pending | the dialog; the destination gone with it |
| All the destination's text deleted (08) | the `w:moveTo` holding only a `w:del` | the paragraph kept, its text a pending `w:del` | the dialog; as 06 |
| Part of the source deleted (09) | a `w:del` nested inside the `w:moveFrom` | - | - |
| The destination moved again (10) | **one** move, the same `w:name`, the source unchanged, the new destination; the old one gone | as check 18 | as check 18 |
| A phrase moved within a paragraph (11) | a `w:ins` and a `w:del`, **not** a move | - | - |
| The source side removed (12) | shown as moved (insertion); saved (the re-run's Save As): the destination written as a `w:ins`, run and mark, its range markers kept | the text kept, plain | the text **kept**, plain |
| The destination's range markers removed (13) | shown as added, and moved; saved (the re-run): the destination written as a `w:ins`, the source as a `w:del`, run and mark each, the source's range markers kept | the destination kept, plain; the source's `w:moveFrom` (and mark) turned into a pending `w:del`, its range markers kept | the destination paragraph gone; the source likewise turned into a pending `w:del` |
| The source's range markers removed (14) | shown as moved (insertion), and deletion; **re-saved** (Jason typed a space in section 2 to make Word save): the destination written as a `w:ins`, its range markers kept, and the source as a `w:del` - Word dissolves this broken pair when it saves | on the source: its run deletion and deleted mark accepted together, the paragraph gone, the destination a pending `w:ins`; on the destination (the re-run): kept, plain, the source a pending `w:del` | on the source: the paragraph restored, run and mark together, the destination a pending `w:ins`; on the destination: kept, plain, as case 12, the source a pending `w:del` |

Who typed or deleted makes no difference but to `w:author`; new revisions carry `w16du:dateUtc`
beside `w:date`. Against the engine as released in 0.2.2, applied to each edited file and compared
section 3 block for block: accept matches Word everywhere measured (01, 03, 04, 06, 07, 08, 10, 12),
and reject matches in 03, 06, 07, 08 and 10. It differs in four places: rejecting an edited move
(01, 04) leaves the typed `w:ins` in the destination range, which Word removes; rejecting a
destination with no source (12) removes the text, which Word keeps; a destination without range
markers (13) leaves its paragraph mark and its partner a move, where Word resolves the mark and turns
the partner into a pending `w:del`; and Word accepts or rejects a deleted paragraph's run deletion and
mark deletion together (14), where the engine lists and resolves them apart - not a move question.
(Case 14's extra space was Jason's, typed in section 2 to make Word save at all; the cases saved
"unchanged", 12 and 13, are byte-identical to their inputs, because Word does not save a file it has
not changed, so only 14 showed what Word writes on saving a broken pair. The re-run saved all three
with Save As, which wrote them, and took 14's accept and reject from its input on either side; the
table has what they showed, fix E below what the engine does with it.)

*(Check 21, run 2026-09-28: all four files were saved with `w:trackRevisions` still on, so they show
typing with tracking **on**, and the tracking-off question stays open. What they show is still worth
having: typed inside another author's insertion (21a), Word splits that `w:ins` around the typist's
own; at its end (21b), the typist's `w:ins` goes after it; inside a deletion (21c), Word splits the
`w:del` around the typist's `w:ins`; inside the typist's own insertion (21d), Word also split it
into three, where the engine extends it - which may turn on the time between the edits, so it is
not taken as settled. The engine's tracked insertion puts text typed inside another's revision at the
edge of that revision, not where it was typed: a defect found from these files and check 20's case
01. (A point inside deleted text is not addressable through the content API at all - its offsets are
the accepted view's, where a deletion has no length - so 21c has no engine counterpart.)*

*(Check 21 re-run 2026-09-28 with tracking truly **off** - no `w:trackRevisions` in any saved
`settings.xml`. **Word makes typed text plain**: inside another author's insertion (21a) and inside
the typist's own (21d) it splits the `w:ins` around a plain run; at an insertion's end (21b) the
plain run follows it; inside a deletion (21c) it splits the `w:del` around a plain run. The engine
keeps text typed inside or at the end of a `w:ins` in that `w:ins` - "veXry", "very Y" - so the
editor's reviewer was right, and both sides change. With check 20 this makes one rule: text typed
where a revision is splits it, and is the typist's `w:ins` when tracking is on and plain text when
it is off.)*

**Fixed 2026-09-28 (unreleased), at Jason's request: the engine now does what checks 20 and 21 show.**

- **A. Text typed where a revision is.** Inside another's revision (a `w:ins`, a `w:moveTo`) the
  revision is split - its second half a copy of its attributes under a new `w:id` - and the typist's
  `w:ins` goes between the halves with tracking on, a plain run with it off; at a revision's end the
  new text goes after it, at its start before it, and before a move's range start that opens there,
  so text typed at the start of moved text is outside the move (case 03). An untracked replacement
  that begins inside a revision is a deletion and then that typing, so its text is plain too (the
  editor's api.test case over "An" in `tracked-changes.docx`). Text typed inside the typist's own
  insertion with tracking on still extends it: check 21's first run saw Word split even that, but
  whether it turns on the time between the edits is not known. Where the typed-into run is not
  directly in the revision (inside a hyperlink in it, say) the split is not attempted and the text
  goes where it did before.
- **B. Rejecting an edited move** removes everything inside the destination's range - text typed
  into it, deletions nested in it - as Word's default "keep original location text" does (cases 01,
  04); text before the range start stays (03). Accepting leaves such edits pending, as before and as
  Word does. What accepting does to text typed into the source was not measured and is left alone.
- **C. A destination whose source is gone** keeps its text, plain, when rejected as when accepted
  (case 12).
- **D. A destination without range markers** is resolved as an insertion, its paragraph mark with
  it - kept when accepted, the paragraph taken away when rejected - and the other side of the broken
  pair, a source range whose name no destination carries, becomes a plain pending `w:del`, its range
  markers kept (case 13). Read from one case; Word may instead dissolve any broken pair when it
  saves (case 14), which the engine does not attempt.
- **E. The rest of a broken move** (after the re-run of 12 to 14, the same day). Saved with Save As,
  Word wrote every half it could not pair as a plain `w:ins` or `w:del`, run and mark, range markers
  kept (12, 13 and 14), and resolving one side of case 14 from its input left exactly what resolving
  it from the first run's re-saved file had: Word dissolves a broken pair when it reads it, so the
  first run's case 14 measured the broken move after all. D is now one rule for either side: a half
  in no named range is resolved as the insertion or deletion it stands for, its paragraph mark with
  it (a source's text and mark accepted together take its paragraph away, as Word did); and after any
  broken move is resolved, whichever side was clicked, every half and moved mark left in the story
  that cannot be paired becomes a pending `w:ins` or `w:del`, range markers kept. A complete move
  resolved leaves the document's other moves alone. The engine does not dissolve broken pairs on
  load or save, as Word does: an untouched part is still saved byte for byte.
  Word's labels agree with this. Read again at the re-run (destination, then source), they are
  12 "moved (insertion)"; 13 "added", "moved"; and 14 "moved (insertion)", "deletion". Word calls a
  half "moved" when a named range holds it, even with no partner, and gives a half without one its
  plain kind. The label also says what rejecting does. A "moved" destination with no source is kept
  (12, 14), as fix C keeps it, and an "added" one is taken away (13), as the rule above does.

Not changed: a deleted paragraph's run deletion and mark deletion - plain `w:del`, not a broken move
- are still two changes, where Word's Accept and Reject took them together in case 14. That changes
what `getTrackedChanges()` lists, so it waited for its own check, check 22, below.
`tracking.test.mjs` holds A to E to Word's files: cases 01 to 04 typed with tracking on, 21a, 21b and
21d with it off, accept and reject on nine of check 20's edited files, and case 14 resolved from its
input on either side, each failing on the code before it.

*(Check 22, run 2026-09-28, Word 16.0.20326.20158: in a new document "Two." deleted whole, the mark
of "Four." deleted alone, and "six." to "Seven " deleted across a mark; listed through Office JS,
resolved there and on the Review tab; five files in `test/fixtures/revisions/check22/`.)* Office JS
lists **deleted text and deleted paragraph marks that touch as one change**, in document order, a
mark's text being `\r`: `Deleted "Two.\r"`, `Deleted "\r"`, `Deleted "six.\rSeven "`. Accepting or
rejecting one resolves all of it, through Office JS and by hand alike (the saved files agree with the
JSON, run boundaries apart): "Two." gone or back, paragraph and all; the lone mark accepted joins
"Four." to "Five six.", whose own mark stays deleted; the third leaves "Five eight.", or "Five six."
and "Seven eight." back. `Paragraph.getTrackedChanges()` lists the changes starting in the paragraph,
their text cut at its end: "Five six." gives `six.\r`, "Seven eight." nothing.

The engine lists six: each deleted mark apart, **before** its paragraph's text, with text `""`, and
each `w:del` apart. Resolving all six leaves what Word leaves, in any order; resolving one does less
than Word's one change would, and a caller counting changes, or pairing them with Office JS's, gets a
different answer. Check 22 could not say whether insertions group the same way, or whether a
different date or author splits a group, so check 23 asked, with markup it inserted itself.

*(Check 23, run 2026-09-28, Word 16.0.20326.20158, nine cases through Office JS.)* **One change is
touching pieces of one kind by one author; the date does not matter.** An inserted paragraph lists as
`Added "Two.\r"`, an insertion across a mark as `Added "five.\rSix "`, a lone inserted mark as
`Added "\r"`, just as deletions do. A deleted paragraph whose mark is an hour younger than its text
is still one change (`del-paragraph-dates`), and so are two touching `w:del` an hour apart, which
Word keeps as two elements (`del-dates`; two with the same date it merged into one element on
insertion, `del-same`). Another author splits: the mark by B apart from A's text
(`del-paragraph-authors`, accepting A's leaving an empty paragraph with B's deleted mark), A's
deletion apart from B's (`del-authors`). A deletion and an insertion that touch are two changes
(`del-then-ins`). Resolving the first change resolved all of it and nothing else, every time. A
group's `date` was its first piece's, the text's rather than the later mark's.

**Fix F, implemented 2026-09-28 (unreleased).** `Body.getTrackedChanges()` groups touching
insertions or deletions by one author - `w:ins` and `w:del` around runs, inserted and deleted
paragraph marks - into one change, the new target kind `group` (its `pieces` the single changes,
its `value` the first's), in document order; a paragraph mark is now listed after its paragraph's
text and its `text` is `\r`, as Office JS gives it. Unrevised text, an unrevised mark, a table or a
block-level content control keeps pieces apart; a bookmark or range end between paragraphs does not.
Moves stay out of groups (Office JS cannot list them at all), and a formatting change is listed where
it stands without breaking a group. Accepting or rejecting a group resolves its runs last first,
then its marks last first. `Paragraph.getTrackedChanges()` lists the changes that start in the
paragraph, cut at its end: a mark before it carrying on into it leaves the pieces it carries on to
the paragraph before. A group of one piece is that piece, so a change that touches nothing is what it
was. Not measured, and left as it was: a revision inside a revision (a deletion of inserted text),
listed apart as before; and what Office JS does when a change cut at a paragraph's end is accepted
from that paragraph (here it resolves the paragraph's part). `acceptAll()` and `rejectAll()` count
changes, so their counts fall where pieces group. `tracking.test.mjs` holds the listing and every
accept and reject to check 22's file and JSON and to check 23's nine cases. *(Check 28, 2026-09-28: formatting changes group too. Bold put on an
italic run and a plain one is one change, `Formatted "alpha beta"`, in Office JS, whatever each run
recorded, so a run's `w:rPrChange` is now a groupable piece of kind `format`, a group of them a
`group` of `revision: 'format'`, and a run whose formatting changed no longer keeps its neighbour
apart. A paragraph's `w:pPrChange` and moves still do not group; a mark's `w:rPrChange`, which groups
with its run's in Office JS (check 27), waits for section 35 to list it.)*

**Enter at the end of a paragraph (check 29, run 2026-09-29, for the editor's ED-005 section 12.16).**
Word puts the new paragraph mark at the caret at the end of a paragraph as in the middle: the
paragraph before the caret ends with the new mark, and the one after it keeps the old. Tracked, that
makes the first paragraph's mark the inserted one (by the typist), whatever the old mark was - Author
A's inserted mark stays on the new line after it (29d), and with tracking off the first paragraph gets
a plain mark and the new line A's (29c; in the middle, 29e, the same). After a Heading 1, whose next
style is Normal, the new line keeps the old mark and turns Normal, and Word records that as a
`w:pPrChange` on it recording Heading 1 (29a); after a Normal paragraph, none (29b). The editor's
keyboard Enter is what this measures; the engine has no Enter at a caret - `insertParagraph(text,
'After')` is Office JS's call, which puts a new paragraph after this one with its properties and,
tracked, marks the new paragraph's mark (section 13), and what Office JS does there has not been
measured. Files in `test/fixtures/revisions/check29/`.

**A list paragraph's indent on reject (fixed 2026-09-28, unreleased, at Jason's request).** The
editor, holding its C4 to check 18's files, found that Word's `reject-all.docx` restores section 9's
three list items with `w:numPr` (`ilvl 0`, `numId 3`) and no `w:ind`, where their `w:pPrChange`
recorded `w:ind left=720 hanging=360` - the indent the level itself gives. The engine wrote the
recorded indent back as direct formatting: the same rendering today, but pinned against a later
change to the list's definition, and the only difference left between its `rejectAll()` and Word's
over the whole document (`acceptAll()` matched everywhere). Rejecting a paragraph-properties change
now drops a restored `w:ind` equal to the indent of the level the restored `w:numPr` names, when the
numbering part has been read (`await pkg.getBody()` or `getPropertyResolver()` reads it); when it
has not, the recorded indent comes back as before. Read from one case. Word's explicit `w:ilvl="0"`
where the recorded `w:numPr` had none is left alone: a missing `w:ilvl` means level 0, and one case
cannot say whether Word keeps the current level or writes 0. `tracking.test.mjs` holds `acceptAll()`
and `rejectAll()` to Word's two files over every block of the document.

**The editor's C5 findings (fixed 2026-09-28, unreleased).** The editor's agreement suite, holding
its accept and reject to the engine's over the revisions fixtures and to Word's own files, found
three differences on main, each confirmed here and fixed. (1) When a paragraph mark goes - a deleted
mark accepted, an inserted mark rejected - Word keeps the **second** paragraph's `w14:paraId`, the
one whose mark survives (check 18's accept-all and reject-all, check 22's `22-accept-whole`); the
engine kept the first's. `joinWithNext` now gives the joined paragraph the next one's own attributes
(`w14:paraId`, `w14:textId`, the rsids), as it already gave it the next one's `w:pPr`; Word writes a
new `w14:textId`, the text having changed. (2) `acceptAll()` and `rejectAll()` could leave changes
listed: accepting a move carried a deletion nested in its moved text out of it (check 20's 06 and
08), and resolving a broken move dissolved the rest of it into a new `w:ins` (13), so the list read
first went stale. They now read the list again after each pass until nothing is left. (3) A row
whose `w:ins` or `w:del` is resolved kept an empty `<w:trPr/>`; Word writes none. Not changed: the
fourth finding, Word's explicit `w:ilvl="0"` on a restored `w:numPr` that recorded none, which the
editor reads as Word keeping the current level - the current level was 0, what a missing `w:ilvl`
means, so the case cannot tell keeping the current level from writing 0. The editor agreed; `test/README.md`
check 25 asks, with an item demoted to the third level in the same tracked change that bulleted it,
so that the recorded numbering has no `w:ilvl` and the current one has 2. *(Run 2026-09-28: that case
edited the list's definition instead - Bullets with only a caret, Tab at a list's first item - which
Word does not track (`docs/word-known-issues.md` entry 1), so it is asked again as 25e/25f with the
paragraph selected. The level-2 case
restored `w:ilvl="2"` as recorded; the level-0 items again had no `w:ilvl` recorded and 0 current,
so the question stays open. It also widened the indent rule: those items recorded
`w:ind w:hanging="360"` alone, part of their level's `left=720 hanging=360`, and Word dropped it too.
The engine now drops a restored indent whose every attribute is the level's, and keeps one with an
attribute of its own; with that, its `rejectAll()` matches `25b` but for the explicit `w:ilvl="0"`.)*
*(25e/25f, run the same day: **Word writes the recorded level.** "Three." recorded `numId 1` with no
`w:ilvl` against a current `ilvl 1, numId 2`, and was restored to `ilvl 0, numId 1` - the recorded
level, and the 0 written out, as in all three rejects. The engine already restored the recorded
level; it now writes the `w:ilvl="0"` too when the restored `w:numPr` names a list but no level, so
its `rejectAll()` matches Word's files exactly for checks 18 and 25. The editor, which writes
`ilvl 0` here, was right.)* `tracking.test.mjs` holds
the paragraph ids and rows to Word's files and every revisions fixture to an empty list after
either "all". Asked in the same message: whether Word keeps a `w:rPrChange` whose recorded properties equal the
current ones (formatting changed and changed back), which the engine kept and the editor drops
(`test/README.md` check 24). **Run 2026-09-28: Word drops it**, whoever changes the formatting back -
bold then unbold by one author (24b), A's bold unbolded by B (24c, which leaves no revision by
either), the Strong style then Ctrl+Space (24e) - and writes no `w:rPr` where nothing is left. Fixed
the same day, unreleased: after a tracked formatting write, `ChangeTracker.settleRPrChange` drops the
run's `w:rPrChange` when its properties are back to what it recorded, and an `w:rPr` then empty.
`Font`'s setters and a hyperlink's restyle both go through it, so a link made and removed under
tracking leaves nothing to review. A change undone only in part keeps its record. **Paragraphs the same (check 26, run the same day).**
Centred then left again by Author A (26b) or by Author B (26c), and Increase Indent then Decrease
Indent (26e, saved as `26d-indented-back.docx`), each left no `w:pPrChange` and no `w:pPr`: Word's
Ctrl+L removed the `w:jc` and Decrease Indent the `w:ind` rather than writing left-aligned or zero
values. The editor's tracker already dropped the record by value. Fixed the same day, unreleased:
after a tracked paragraph-properties write, `Paragraph.settleFormatting` puts the recorded properties
back and drops the `w:pPrChange` when the paragraph is as it was - Office JS's paragraph formatting
(alignment, indents, spacing, outline level) the same read resolved from both, and everything else
(the style, the list) written the same - since the engine's setters write `w:jc="left"` and
`w:ind w:left="0"` where Word removes the values. Without the `PropertyResolver` only properties written
the same count. The setters and the list writes (`attachToList`, `detachFromList`, `ListItem.level`)
all settle.

**TODO (Jason, 2026-09-28: worth a check later), half answered 2026-09-30.** With tracking **off**,
`paragraph.alignment = 'Left'` wrote `w:jc="left"` and a zero left indent `w:ind w:left="0"`, where
Word's Ctrl+L and Decrease Indent removed the direct values (measured then only with tracking on,
check 26). Jason measured Ctrl+L with tracking off in Word 2010 and Word 15 the same day (the
editor's files; section 38 item 3): it removes the `w:jc`, so the alignment setter no longer writes
a value the paragraph already inherits. Decrease Indent with tracking off is still unmeasured, and
the left-indent setter still writes `w:ind w:left="0"`.

**A revision's date, found by check 23.** Office JS gave `w:date="2026-09-28T01:00:00Z"` as
`2026-09-27T15:00:00Z`: Word reads `w:date` as local wall-clock time, the `Z` notwithstanding, and
writes it that way too, with the true UTC in `w16du:dateUtc` (check 22's files: `w:date` 10:54Z,
`w16du:dateUtc` 00:54Z, Jason's time zone being UTC+10). `TrackedChange.date` reads `w:date` as
UTC, so a Word-made revision's date is out by the author's offset, and the engine writes `w:date`
in UTC without `w16du:dateUtc`, so Word shows its revisions shifted the other way. The model keeps
`w16du:dateUtc` through a re-marshal. Proposed, not scheduled: read `w16du:dateUtc` when present,
else `w:date` as local time; write both, as Word does. It turns on the time zone of the process,
which is why it waits for a decision, which the editor will follow too (its ED-005 section 12.5 item
12, docx4j-ts-editor 8ff3051: it reads and writes `w:date` as UTC as the engine does). Writing
`w16du:dateUtc` is possible: the model has `CTTrackChange.dateUtc` (an `XmlCalendar`), and the
facade's prefix table declares `w16du` on the root. But nothing adds `w16du` to `mc:Ignorable`, which
Word's own documents list (check 22's: `w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du
wp14`) and a created document lacks altogether. Under Markup Compatibility, a consumer that does not
understand a namespace not declared ignorable must reject the markup, so writing the attribute needs
that declaration ensured (the objects facade's job, a CR there) or has to be limited to documents
that already declare it. Whether a given Word version would refuse it has not been checked.

**Decided 2026-09-28 (Jason), for the engine and the editor alike; implemented the same day, not
released.** Reading: `TrackedChange.date` is `w16du:dateUtc` when the markup has it, else `w:date`
read as local wall-clock time (a `w:date` with a non-zero offset, which Word does not write, as it
says), through the new `revisionDateOf`. Writing: `w:date` on the local wall clock with a `Z`, as Word
writes it (`wordCalendarOf`), and `w16du:dateUtc` in UTC. A `Body` asks the package's tracker for
one bound to its part (`ChangeTracker.forPart`); before writing `w16du:dateUtc` that tracker makes
the part's root list `w16du` in `mc:Ignorable`, appending it when absent, and the facade declares
the prefix - docx4j's own answer to the same problem, the writer adding its prefix to the root's
`ignorable` (`Paginate.declareW14Ignorable`, `DocumentSettingsPart`'s w14/w15). Jason chose that
over waiting for the objects package, which has filed objects-ts/CR-008 (a marshalled part declares
the Office extension namespaces it uses as ignorable) for every writer; the engine does not depend on
it. A created document therefore gains `mc:Ignorable="w16du"` with its first revision; a Word
document's list, which names `w16du` already, is unchanged. The package's own `changeTracker`, bound
to no part, writes `w:date` alone. `calendarOf` and `dateOf` keep their UTC meaning. "Local" is the
process's time zone, as it is the add-in's for Office JS; the tests hold in UTC, UTC+10, UTC-4/-5 and
UTC+5:30. Whether a Word version that does not know `w16du` refuses a part that declares it ignorable,
as the specification says it must not, has not been checked (objects CR-008 notes the same).

**Comments, the same rule (Jason, the same day).** `Comment.creationDate` is the comment's
`w16cex:dateUtc` when the document has one for it (its paragraph id to a durable id through
`w16cid:commentsIds`, to the date through `w16cex:commentsExtensible`, both read from their XML when
the comments load, so a document whose comments are only read keeps those parts byte for byte), else
`w:date` read as local time. `loadAndSave.docx` shows the convention with a second author: `w:date`
18:21, `w16cex:dateUtc` 23:21 (UTC-5); `creationDate` said 18:21 UTC before and says 23:21 now. A new
comment's `w:date` is on the local wall clock, and its `w16cex:dateUtc`, written when the document
has that part (none is created, as before), is now the date the caller gave: it was stamped with the
time of the call whatever `date` said, so a co-editing room's comment carried two different times.
What Office JS's `Comment.creationDate` returns was not measured; the rule is taken from revisions.

Check 21 asks, beside it, what Word does to text typed with tracking **off** inside
another author's insertion, at its end, and inside a deletion: the engine keeps it in the `w:ins` it
lands in, and the editor's api.test holds the editor to that.

## 30. What the editor wants in the next release, and what it costs (2026-09-27)

Relayed with Jason's intent that these land if they fit, the editor's own priority order preserved.
Estimates are mine, and are the reason the order below is not quite the editor's: two of its Tier 1
items are cheap and two are not.

| | Item | Section | Estimate | Note |
|---|---|---|---|---|
| 1 | The revision-id counter reads every part | 28.2 | 2 h | **A defect, not a feature**: ids collide today. Phase D's `readContents` device keeps `nextId` synchronous |
| 2 | Tracked dates to the minute | 28.2 | 1 h | Also a defect in effect: per-second revisions do not group in Word |
| 3 | `pkg.withTracking` | 28.1 | half a day | The workaround the editor least wants to ship. Three leak paths to test, all named |
| 4 | Caller-chosen ids for lists and custom XML parts | 24 | half a day | Filed 2026-09-26; a new data part is refused in a room without it |
| 5 | `pkg.styles.ensure` and the six note styles | 22.2 | half a day | Retires a Word-definitions fallback table in the editor |
| 6 | `insertComment` / `reply` options and rich content | 28.3 | half a day | The `id`-unused check spans three parts |
| 7 | `matchRegExp` and group references | 26 | half a day | Three traps named in its review note; `findAll`'s shape has to change |
| 8 | The `ShimmedDocument` type | 22.1 | 1 h | Retires the console's copy |
| 9 | The located wrong-type error alone | 27 | 2 h | The rest of 27 is covered by the editor's split design |
| - | CR-006, XPath over the tree | CR-006 | 2 to 3 days | The editor measured the marshal at 349-411 ms on its 255-page main part against 975 ms for the first unmarshal, so no cache is needed and my section 2 caution is answered. Nice-to-have: block-level hits by position are acceptable meanwhile |
| - | A move resolved as one change | 29 | 1 to 2 days | Not requested; the editor pairs the halves itself. Bigger than it looks - four markers, and `getTrackedChanges` arguably presents one change |

Items 1 to 9 are about three and a half days and remove nine workarounds. CR-006 and the move fix are
each a piece of work of their own and neither is asked for, so the natural release is 1 to 9, with
1 and 2 going in regardless because they are defects. That is the recommendation; the decision is
Jason's.

**Decided 2026-09-27:** items 1 to 9 and CR-006, one commit per item and one release; the move fix
out. Section 31 records what landed and the review of it.

## 31. The release section 30 scoped: what landed, and a review of it (2026-09-27)

**Scope, set by Jason 2026-09-27:** section 30's items 1 to 9 and CR-006, one commit per item and one
release at the end; the move fix (section 29) is out. What landed, in order:

| | Item | Section | Commit | Note |
|---|---|---|---|---|
| 1 | The revision-id counter over every part | 28.2 | `401ff59` | `annotationIdFloor`, seeded by `seedAnnotationIds()` through Phase D's private reads, so `nextId` stays synchronous |
| 2 | Tracked dates to the minute | 28.2 | `b541bec` | Truncated where the default date is taken; a `trackedChangeDate` the caller sets is written as given |
| 3 | `pkg.withTracking` | 28.1 | `573fd28` | Asynchronous only, where 28.1 sketched a synchronous overload too: it awaits the seed of item 1 before `fn` |
| 4 | Caller-chosen ids | 24 | `f027cee` | `numbering.newList({ numId, abstractNumId })`, `restart(numId, { newNumId })`, `customXmlParts.add(xml, { itemID, partName })` |
| 5 | `pkg.styles.ensure` | 22.2 | `e0319fd` | The nine definitions docx4j's `styles.xml` comments out, in `spliceableStyles.mts` |
| 6 | Comment options and rich content | 28.3 | `a572656` | |
| 7 | `matchRegExp` | 26 | `00a7376` | And Word's wildcard grouping, which had never been implemented: `(` and `)` were escaped to literals |
| 8 | `ShimmedDocument` | 22.1 | `8253b72`, `afbfe17` | |
| 9 | The located wrong-type error | 27 | `7c90cbd` | `PartUnmarshalException` |
| - | XPath over the tree | CR-006 | `7368f8c` | CR-006 section 5's docx4j oracle followed after the review: 46 XPath goldens, zero differences (CR-006 section 9.1) |

**0.6.0 was released on 2026-10-25** (tag `0.6.0` at `92083f2`, published by `push-to-npm.yml`
from the GitHub release, with provenance; the tarball, shasum `136fbd93`, checked identical, file for file, to a pack
of the built tag, and a clean consumer install smoke-tested: a write into a content control at a paragraph's end, the
Word shim, a save and reload, `Texts.of`, Markdown and the async `outline()`) with sections 53 to 63 (a resolved view
doing nothing; comments as Word resolves them; a cell's last paragraph kept; a bound date's zone; `Font` over every
run; Office JS's characters written back; a bound block control holding one paragraph; fields split; writes into a
placeholder, placeholders in Word's form with a glossary, a write at a paragraph's End as Word's; checks 52 to 70),
CR-005 section 10, CR-008 phase 2, CR-010 sections 14.9 and 15, CR-011, CR-012 phases 0 to 4 and 6, CR-013, CR-014
phases 0 to 3 and CR-015, over `@docx4j/generated-objects-ts` 0.5.0 and `@docx4j/jsonix` 3.8.0 (Jason: "Release
core-ts 0.6.0 now on objects 0.5.0", leaving the objects package's CR-014, its highlight palette, to its next
release). The editor was asked before the release (nothing further wanted; the release notes state the objects
requirement and that `pkg.normaliseOnSave` can be switched off, as it asked) and ran its suites against `10cfe9b`
first: no finding, every difference one its install checklist predicts (its ED-008 section 8.8).

**0.7.0 was released on 2026-11-09** (tag `0.7.0` at `d4b7c8f`, published by `push-to-npm.yml` from the GitHub
release, run 42541068398, with SLSA provenance). The tarball's shasum, `cbd1ea31`, is the one a `npm pack --dry-run`
of the version commit gave after a clean `npm ci`, typecheck and 1,972 of 1,972 tests, 348 files. A clean consumer
install from npm, which brought `@docx4j/generated-objects-ts` 0.8.0 and `@docx4j/jsonix` 3.13.0, was smoke-tested:
the content API and the Word shim, a save and reload at each value of `repair`, `Texts.of` and Markdown, the five
lists on `lastSave`, and the editor's exports, by the package's name. It carries sections 60.9 and 64 to 66 (the
writers' rule for Office JS's characters exported; three search fixes; the measurement setters within Word's storage,
checks 71 and 71b; a `w14:paraId` on every paragraph and row the API adds, check 80), CR-012 sections 23.7 and 24 to
29, CR-014 section 15, CR-016 to CR-018, CR-020, CR-021, CR-024, CR-025 with sections 8 to 10, CR-026, CR-027,
CR-028's D10 and D11, and CR-029 to CR-031, over `@docx4j/generated-objects-ts` ^0.8.0 and `@docx4j/jsonix` ^3.12.0
(Jason: "commit then do the release steps"). It is a minor version: loads and saves that worked in 0.6.0 now refuse,
each with its switch, as the release notes set out first. The editor was asked before the release ("is there anything
else we should do before we prepare to release? ask the editor") and ran its suites against `bb653ea`. Nothing
blocked it: every difference is one its install fixes (its ED-008 section 8.8, item 18). It asked for two sets of
exports: UPSTREAM-24's, which `8929de1` had already made, and UPSTREAM-25's, made for this release at `120dcbf`
(section 60.9). CI passed on `bb653ea` and on the version commit.

**0.8.0 was released on 2026-11-11** (tag `0.8.0` at `3303cdb`, published by `push-to-npm.yml` from the GitHub
release, run 42953859503, with SLSA provenance, sigstore log index 3801196582). The tarball's shasum, `41605860`, is the
one a `npm pack --dry-run` of the version commit gave after a clean `npm ci`, typecheck and 2,028 of 2,028 tests, 358
files. A clean consumer install from npm, which brought `@docx4j/generated-objects-ts` 0.8.0 and `@docx4j/jsonix`
3.13.0, was smoke-tested with `xpath` beside it, the package's optional peer for custom XML: Word fragments bound, a
package inserted by `insertOoxml`, a DOCTYPE's entity expanded with `xml.doctype`, a relationships part that isn't well
formed read short and its save refused, and `./node`, by the package's name. It carries:
- CR-005 section 11 with sections 11.6 and 11.7: Word fragments, and `insertOoxml` reconciling and placing a package as
  Word 365's own does. That settles open question 5, measured through the portfolio's bridge rounds insertooxml-46 and
  insertooxml-join;
- CR-032 and CR-033;
- CR-001 section 27, every golden recut from docx4j 17.3.6.

It is over `@docx4j/generated-objects-ts` ^0.8.0, unchanged (Jason: "i think we'll release This package first", leaving
CR-028 phase 2 for the objects package's 0.9.0; "start the 0.8.0 steps"; "publish"). It is a minor version, and the
release notes set out first what now behaves differently:
- `insertOoxml` merges a package's styles, lists and notes and joins its paragraphs as Word does, with no switch
  (Jason: "i don't think we need an opt-out switch");
- `applyBindings` fills Word's own `w15` rich text over Flat OPC;
- a DOCTYPE is refused where ECMA-376 Part 2 forbids one, and read within limits elsewhere;
- a relationships part that isn't well formed is read short, and its save refused unless `repair` is `'word'`.

The editor ran its suites against `75ab026` before the release and nothing blocked it. The one change it needed, its
companion's `insert_ooxml` keeping whole blocks at a container's edges now that `Start` and `End` join, is on its side
(its `8da05e8`). It asked for no exports. After the release it installed 0.8.0 from npm, every suite passing (its
`46efb66`), which completes its ED-005 proposal 46. CI passed on `75ab026` and on the version commit, on Node 18, 20
and 22.

**0.9.0 was released on 2026-11-18** (tag `0.9.0` at `2c4325e`, published by `push-to-npm.yml` from the GitHub
release, run 44229391058, with SLSA provenance, sigstore log index 3959819933). The tarball's shasum, `8519e3db`, is the
one a `npm pack --dry-run` of the version commit gave after a clean `npm ci`, typecheck and 2,077 of 2,077 tests, 360
files. npm took about four minutes to list it after accepting the publish. A clean consumer install from npm, which
brought `@docx4j/generated-objects-ts` 0.9.0 and `@docx4j/jsonix` 3.13.0, was smoke-tested by the package's name:
- a file holding two `w:body` read as Word's save reads;
- the picture placeholder's exports present;
- `shadingColor` written and read through `Word.run`, `Word.supported` listing it;
- a save.

It carries:
- section 67: Office JS `shadingColor` on `Table`, `TableRow` and `TableCell`, as Word 365 writes and reads it in the
  portfolio's round core-ts-table-shading;
- CR-005 section 10.2: the picture placeholder exported for the editor, and a mapped picture control's picture fitted
  inside its box as Word 365 fits it;
- CR-028 phase 2: a child given more than once read as Word 365 reads it, through the objects package's 0.9.0 (its
  CR-022), held to Word's saves of docx4j 17.3.6's `repeated/`;
- CR-031 section 9, which changes no code.

It raises `@docx4j/generated-objects-ts` to ^0.9.0, over `@docx4j/jsonix` ^3.13.0 as before. Jason's word was: "push,
then ask the editor whether it wants anything else from us prior to a release. if no, then let's release". When the
editor's first run was cut short, he chose "Wait for the editor". It is a minor version, and the release notes set out
first what now behaves differently, with no switch for any of the three:
- a repeated child is joined or merged where 0.8.0 kept the last copy;
- a mapped picture control's picture is fitted inside the drawing's box where 0.8.0 kept the box;
- `Table.getCell` throws `ItemNotFound` at a vertical merge's continuation, where 0.8.0 returned it.

The editor asked for nothing more. Its first run against `5a9a642` stopped partway, when the machine ran short of memory;
build, typecheck and its locales check had passed. Its rerun, on a trial of its main `8bc92bb` with its picture-placeholder
and shading-color branches merged, objects 0.9.0 from npm and this package packed from `5a9a642`, passed everything:
model 1,667 (8 skipped), relay 11, editor 292, companion 44 and Chromium 323 of 323. Its round-trip tests ran unchanged,
and none of its own files repeats an element. CI passed on `5a9a642` and on the version commit, on Node 18, 20 and 22.
After the release the editor installed 0.9.0 from npm with objects 0.9.0 (its `aa27324`), whose dist is file for file
the `5a9a642` build it tried, and merged both branches (`df96540`, `1326b7a`), every suite passing. Its record is its
ED-005 section 1.16 (`355ff17`). None of the 266 Word files its tests read gives one of the containers twice in one
parent, so the joins are tested here, not there.

**0.10.0 was released on 2027-01-02** (tag `0.10.0` at `bd9abe8`, published by `push-to-npm.yml` from the GitHub
release, run 53259797917, with SLSA provenance, sigstore log index 4700012599). The tarball's shasum, `f27fa383`, is the
one a `npm pack --dry-run` of the version commit's tree gave after a clean `npm ci`, typecheck and 2,814 of 2,814 tests
on Node 24 and on Node 18, 496 files. npm listed the version about four minutes after accepting the publish and served the
tarball about eight minutes after it, so a clean install fails in between. That install, which brought
`@docx4j/generated-objects-ts` 0.11.1 and `@docx4j/jsonix` 3.13.0, was then smoke-tested by the package's name:
- a document created with `language: 'fr-FR'`, saved, loaded and read by `Texts.of` and `PlainText.of`;
- `getSections()` and `Inspect.of` on it, and its paragraph read through `Word.run`;
- a document with ONLYOFFICE's `pic:nvPr` saved after an edit, the element on `lastSave.dropped`.

It carries 87 commits since 0.9.0:
- sections 68 to 79 here;
- CR-001 sections 29 to 33 (list number formats and where a level starts) and CR-007 section 9;
- CR-012 sections 27 and 31 to 39: linked controls, labels and struck text, the views, `fields: update`, equations,
  SmartArt and chunks;
- CR-018 section 7 (malformed dates) and CR-025 sections 11 to 13, 15 and 16;
- CR-034 and CR-040 (emoji), CR-035, CR-037's phase 1, CR-038, CR-039's phase 1 and CR-041;
- CR-036's phases 0 to 3 (the inspector);
- CR-042 (the language policy), sections 13 and 14 with it.

CR-023's adapter is in the repository and not in the package. The release raises `@docx4j/generated-objects-ts` to
^0.11.1, from ^0.9.0. It is a minor version, and the release notes set out first what now behaves differently: the
default text output before all, where `{ list_labels: false, struck: 'asis' }` leaves list labels and the marks round
struck text out of plain text, as 0.9.0 did.

Jason had held the release since 29 December ("do not release 0.10.0"). On 2 January they ordered its preparation ("do
those 3 things for the release": the Word round core-ts-new-documents, the notes, and telling the editor). Then they had
CR-025 sections 15 and 16 built for it, and said "ask the editor whether it is happy for us to release". The editor
(docx4j-ts-editor) was, and asked for no change. It had read the notes, and edited and saved 3,405 sample documents
with this code. Its suites ran on a build of `bee68fa`, the last commit before the version's, with its source unchanged:
421 of 422 Chromium tests passed, the other expecting `fields: 'update'` refused, and 2,456 of 2,461 unit tests, the
other five pinning 0.9.0's behaviour. It didn't run its tests inside VS Code or its review tests in Firefox and WebKit,
and opened nothing in Word. It stays on 0.9.0 (its range is ^0.9.0) until it can show a person a refused save
(`SaveLossException`). CI passed on `bee68fa` and on the version commit, on Node 18, 20 and 22. Jason's word for the
release was "yes".

**0.5.0 was released on 2026-10-19** (tag `0.5.0` at `05e1370`, published by `push-to-npm.yml`
from the GitHub release; the tarball checked identical, file for file, to a pack of the built tag, and a
clean consumer install smoke-tested with the jsonix factory compiled strict) with sections 43 to 52
(refusals first; accepting and rejecting fields, notes, bookmarks, the parts only removed content
referenced, pictures, every story and equations; an SVG picture's image, checks 44 to 47), CR-010
(every branch of `mc:AlternateContent` kept on load; checks 42 and 43), CR-001 sections 22, 23, 25
and 26, CR-005 section 8.1 item 4, CR-007 section 8, CR-008 phase 1 and CR-009 section 8, over
`@docx4j/generated-objects-ts` 0.4.2 and `@docx4j/jsonix` 3.4.2. The editor was asked before the
release (nothing further wanted) and ran its whole suite, with its `mce-keep` branch, against
`7b5dbc1` first.

**0.4.0 was released on 2026-10-09** (tag `0.4.0` at `1c76afa`, published by `push-to-npm.yml`
from the GitHub release; the tarball checked identical, file for file, to a pack of the built tag,
and a clean consumer install smoke-tested) with sections 41 and 42 (Word's built-in styles in
`styles.ensure`; columns in Word's three layout modes, checks 39 to 41), `Body.insertTable` in
Word's default form, CR-005 sections 8 and 9 (the `html` module and the XHTML bind step; picture
bindings, checks 37 and 38), the XPaths reader taking the schema's unqualified attributes, and
parity on docx4j `VERSION_17_3_2`. The editor was asked before the version was fixed (no API
changes wanted) and ran its four verifications and its whole suite against the tag before the
publish; `Body.insertTable`'s form was the one divergence it found, fixed before the tag.

**0.2.2 followed the same day** with section 29 (a move accepted or rejected whole, from Word's Review
tab by hand, since Office JS cannot list a move), section 25's case F (Word's rule for a link over
part of another), section 32 item 1 (the grapheme filter) and section 34 (`noteAnnotationIds`, and
`highestAnnotationId` and `MARKUP_TYPES` exported for it); the editor ran its suites against the tag
twice, and the published tarball was checked identical to a pack of the tag.

**0.2.1 followed on 2026-09-28** with section 25 (the Hyperlink style, after its check in Word),
section 32 item 2, section 33 and CR-006 section 10, and a defect found in the hyperlink setter on
the way; the editor ran its suites against the tagged commit before it was published, and the
published tarball was checked identical to a pack of the tag.

**Released 2026-09-27 as 0.2.0**, not 0.1.6: it re-exports the objects 0.3 facade, wildcard
parentheses now group, and `TrackingHost` gained two required members, so a `^0.1.x` range must not
pick it up. The published tarball was checked identical to a pack of the tag, and a clean consumer
install of it smoke-tested.

**A review of `adce961..7368f8c`**, asked for before the release: fifteen findings, each reproduced
against the build or read in the code. Every fix below has a test that fails on the code before it.
The numbers are the review's.

*Change tracking.*

1. **An id given out inside `withTracking` was reissued after it.** The counter lived on the
   tracker, and `withTracking` put the document's tracker back with the counter it had before the
   call, so the first revision after the call took the id of the call's last one: ids 1, 2, 2 for
   Ada, the agent, Ada - the sequence of this release's own "nests over an on setting" test, which
   checked only the authors. The counter is now the package's (`TrackingHost.annotationIdCounter`),
   a document having one id space whatever trackers it has; it is forgotten when the mode is set,
   as the tracker was, so that a fresh scan sees what arrived by other routes. `withTracking` no
   longer touches the tracker. The floor is consulted on every id, so a seed awaited after the
   first id still counts.
2. **Calls that overlapped broke each other.** `withTracking` saved package-wide state and put it
   back in a `finally`, so two calls that overlapped and ended in the other order left the package
   with the first call's author and tracking on for good. It now keeps the running calls in order:
   the latest one's markup applies, the one before it again when it ends, and the package's own
   when the last ends; a nested call hands back to its outer one. What it cannot do is attribute:
   the markup is the package's while a call runs, so **during an overlap the later call's author
   applies to every edit**, since nothing here can tell which asynchronous call an edit came from.
   The method's doc says so; a caller whose calls must record different authors awaits one before
   starting the next.
3. **Every call re-read and re-scanned.** Each `withTracking` re-read every untouched `/word/` part
   for the seed, and its fresh tracker rescanned every unmarshalled tree on its first id. The
   package's counter removes the rescan. The seed now remembers each part with what it read: `true`
   for a part holding only its source bytes (new: `XmlPart.isUntouched`), which cannot change, and
   otherwise the array `getBytes()` returned, which is the same until the bytes are set again.

*Four calls threw after changing the document.* Each now refuses before it writes.

4. **`newList` with a `numId` in use** wrote the `w:abstractNum` and then refused the `numId`,
   leaving an orphan to be saved: in a room, one per refused allocation. Both ids are settled first,
   and an id refused for its form is refused before a numbering part can be created for it.
5. **`insertComment([])` and `reply([])`** placed the markers and then refused the content, leaving
   a `commentRangeStart`, a `commentRangeEnd` and a `w:commentReference` naming an id with no
   `w:comment`. (Not opened in Word, so what Word makes of such a file is not claimed here; the
   reference to a missing comment is.) The content is checked first; `reply`'s check for an anchor
   now also runs before its first insert, not after it.
6. **`customXmlParts.add` with a malformed `itemID`** was refused after the data part had been
   related from the main document part, leaving it in the package without a properties part and
   out of `customXmlDataStorageParts`. The id is checked first.
7. **`styles.ensure`** wrote the first styles of a closure and then threw at an unknown id, without
   refreshing the resolver. The closure is now worked out against a private read before anything is
   written. Its doc comment said it threw `ItemNotFound`; it throws `Docx4JException` naming the id,
   and the doc now says so (the content API's only `ItemNotFound` is the list module's, and a second
   one for this was not worth making).

*The rest.*

8. **`Range.replaceText` had no group references.** Section 26 gave them to the paragraph's and
   the body's `replaceText` and missed the range's, so `$2$1` was inserted literally.
9. **`numId: 0` was accepted.** A `w:numId` of 0 in a `w:numPr` means "not numbered"
   (`detachFromList` writes it), so a list given it numbers nothing. A `numId` is now from 1; an
   `abstractNumId` may be 0.
10. **`Body.select` returned the wrong views.** Its map kept the first view put for an object and put
    a paragraph's run items first, so an inline content control came back as a `Range`; it mapped
    only top-level tables and one level under each run item, so a nested table or a `w:t` in a
    hyperlink came back as a bare `Bound`; and an attribute or text node came back as its element's
    view, losing which attribute matched. Now the most specific view is put first at every depth
    (controls, then tables, rows and cells, then paragraphs, then runs); a `w:r` or anything in one
    maps to the paragraph's `Range` wherever the run sits (a hyperlink, an insertion or deletion, an
    inline control); a `w:hyperlink` and the other run-level holders are `Bound`s, as the doc comment
    always said; and an attribute or text node is always the `Bound`.
11. **`customXmlParts.add` with an `itemID` needed `load()` first**, because its uniqueness check went
    through the views, which throw for a part not yet parsed. It checks the package's index of the
    parts instead, which needs no parse.
12. **`styles.ensure`'s text check could cost the round trip.** A document that has the styles but
    writes `w:styleId='X'` or another prefix missed the check, and the part was unmarshalled - and so
    re-marshalled on save - though nothing was added. A miss now falls to a private read; the part is
    unmarshalled only when something is added.
13. **`pkg.selectObjects` marshalled the part twice**, once only to ready the engine - a marshal the
    editor measured at 349 to 411 ms on its 255-page main document part, spent on every select. `XmlPart.selectObjects` readies the engine on the
    snapshot it evaluates (CR-006 section 9).
14. **Wildcards.** The review called section 26's change of meaning a regression; it is not.
    Parentheses group in Word's wildcards, so the old literal match was the defect, and this finding
    is dismissed. Two things in it stand: the code comment claimed no expression that worked before
    changes meaning, which is false (`f(x)` matched the text "f(x)" and now matches "fx"), and an
    unbalanced parenthesis threw the translation's `SyntaxError`, quoting a pattern the caller never
    wrote. The comment is corrected, and an invalid wildcard pattern throws a `Docx4JException`
    naming the caller's pattern, with the `SyntaxError` as its cause.
15. **`styles.ensure` re-created the facade's `deepCopy`** (`copyStyle` and `stripParents`, which
    CLAUDE.md says not to do), on the premise that `deepCopy` would follow `PARENT` into the default
    tree. It cannot: the runtime defines `PARENT` non-enumerable. `deepCopy` it is.

## 32. Three findings from the editor's E4.a (2026-09-27)

**Found by** `plutext/docx4j-ts-editor` ED-005 section 12.1 (E4.a landed 2026-09-27 on 0.2.0): its
find matches through `searchPattern` and `matchesOf` and is held to `body.search` over every
fixture by an agreement suite (38 fixtures, more than a thousand queries, over ten thousand hits),
and its Replace and Replace all are held to `search` plus `insertText(…, 'Replace')` by its
`api.test.mts`. Everything agrees but for these; none is scheduled.

1. **A hit that splits a grapheme cluster.** `search` returns 12 over the editor's fixtures: under
   the wildcard `[!a-z ]`, each half of an emoji's surrogate pair (the wildcard branch compiles
   without `u`, so `?` and a class match one UTF-16 unit), and in Arabic a letter without the
   combining tashkeel mark that follows it (`[!a-z ]`, and `\p{L}+` with `matchRegExp`, which stops
   before a combining mark). A `Range` over half a surrogate pair is not text a person can see, and
   replacing one splits a run inside a cluster, which the editor never does (its ED-001 section
   3.7). The editor drops such hits; its suite leaves them out of this package's list and pins
   their count, so the two agree the day this does. Asked: `searchMatches` drops a match whose ends
   are not grapheme boundaries (`Intl.Segmenter`, checked only for a paragraph with a code unit at
   or above U+0300, which is what the editor does and costs nothing on Latin text); and the
   wildcard branch counts code points (a class or `?` over a surrogate pair), if that can be done
   without the `u` flag the branch cannot take (section 26's review, item 2). *(The first half done
   2026-09-28, scheduled by Jason beside section 29: `matchesOf`, which every search, `findAll` and
   `replaceText` go through, drops a match whose start or end is not an `Intl.Segmenter` grapheme
   boundary, computed only for a text with a code unit at or above U+0300; a runtime without
   `Intl.Segmenter` keeps every match. So `[!a-z ]` no longer returns either half of an emoji and a
   replace cannot split one. The second half - a wildcard `?` or class counting code points, so that
   `?` over an emoji is one hit rather than none - is not scheduled.)*
2. **A stale `xml:space="preserve"` after `splice`.** `Paragraph.splice` sets `space = 'preserve'`
   when the new value needs it and never removes it, so a `w:t` shortened from "Font styles " to
   "Font X" keeps the attribute; the builders' `t()` writes it only where the text needs it, as
   Word does. The same text either way, but the editor's export and this package's differ in a
   byte-level comparison, which the editor's `api.test.mts` tolerates for exactly this attribute
   with this section as the reason. Asked: `splice` removes `space` when the new value no longer
   needs it (the same test as the one that sets it). *(Fixed 2026-09-28 for 0.2.1, the editor
   having asked for it when told the release was proposed: the four places in `Paragraph.mts` that
   set `space` - a splice, an insertion extending a `w:t`, the head of a split, an own insertion
   extended under tracking - share one `setText`, which sets it when the text needs it and removes
   it when it does not, the builders' test.)*
3. **Word's special characters.** In a find without wildcards Word reads `^p` as a paragraph mark,
   `^t` as a tab and `^^` as a caret; `searchPattern` escapes `^`, so `^t` finds the two
   characters. The editor does not offer them (`\t` in an expression finds a tab, and `^p` could
   never match, since no search crosses a paragraph, section 29). Recorded, not asked: for an
   Office JS add-in's `search('^t')` to find what it finds in Word, this is where it would go. *(Done since: CR-012
   phase 4 (`9307bdb`, 2026-10-21) gave a plain query Word's Find codes, `^t` and `^^` among them, each held to Word 365
   in check 48b (`search.mts`, `FIND_CODES`), and CR-014 phase 3 (`87bbb38`, 2026-10-22) `^p`, held to check 52.
   Recorded 2026-10-23. Item 1's second half, the wildcards' code points, waits on check 58, which measures Word's `?`
   and `[!a-z ]` over an emoji first.)* *(Check 58, run 2026-10-23, case 13: Word's `?` matches the emoji as one
   character, and matches the paragraph's mark at its end. `?`, `[!a-z ]` and `[!a-z ]@` match nothing in an Arabic
   word with its fathas, and the negated class nothing in the emoji. Decided as recommended (Jason, 2026-10-23):
   **K4**, `?` matches a code point, as Word's does (implemented the same day: `searchPattern`'s wildcard `?` takes a
   surrogate pair whole, still without the `u` flag, section 26's item 2). **K5**, a wildcard doesn't match the paragraph mark, a departure.
   The reason is not `replaceText`, whose `?` would join paragraphs in Word too: a mark that `search` finds and
   `replaceText` refuses has its precedent in a plain `^p` query (CR-014 phase 3), so following Word would be cheap,
   `searchMarks` plus the refusal. It is that check 58 measured one paragraph only. Whether `?` matches a cell's or a
   row's end, or a mark inside a control, is unmeasured, and that is where `^p` needed care. One more check of those
   places would let it be followed by the `^p` route: check 59, written 2026-10-23 at Jason's word ("let's do small
   check 59 now"; `test/README.md`), searches them with `?`, `[!A-Z]`, `^13` and `Q?Z`. Run the same day: Word's
   wildcards match a paragraph mark exactly where `^p` does, and not elsewhere. That is a mark between paragraphs, one
   inside a cell, and one inside a block control, its last paragraph's included. It is never a cell's or a row's end, nor
   anything across a table's edge. `^13` is the mark's wildcard code. Every other hit is this package's already.
   **K7**, follow it now (Jason, 2026-10-23: "K7 yes, follow it now"), implemented the same day by the `^p` route.
   `Range.search` with wildcards over a range across paragraphs, or holding its mark, joins the paragraphs of each run in
   one cell (or in none) by the marks a hit may hold. Those are the paragraph's own (`markText` `\r`), never a cell's end
   or a deleted mark, and the last one only where the range holds it. The wildcard pattern runs over that text
   (`wildcardMatchesAcross`: `?` and `*` cross a mark, `^13` is one), and a hit ending with a mark holds it.
   `Paragraph.search` with wildcards searches its 'Whole' range, its own mark included. `Body.search`, and so a block
   control's, searches its 'Content' range, without the last paragraph's mark, as Word's control search does (case 5).
   `replaceText` with wildcards refuses, before anything changes, where a hit holds a mark (`refuseWildcardMarkReplacement`),
   as a plain `^p` query is refused. Check 59's run through the shim is Word's in every scope (`readers.test.mjs`), and
   check 58's case 13 differs only by K6's `[!a-z ]@`. `npm test`: 1,494 pass.)* **K6**, the classes over the emoji and the Arabic letters, not
   followed: this package already finds nothing there for `?` and `[!a-z ]`, through the grapheme filter, and
   `[!a-z ]@` keeps finding them.)*

## 33. A finding from the editor's E4.b: `parseXml` does not throw in a browser (2026-09-27)

**Found by** `plutext/docx4j-ts-editor` ED-005 section 12.2 item 3 (E4.b, the parts panel made
editable, on 0.2.0). `parseXml` is `Jsonix.DOM.parse` over the runtime's DOM, and its comment says
it "throws on malformed input". In Node, over xmldom, it does. In a browser it does not: Chromium's
`DOMParser` returns the document up to the error with an XHTML `parsererror` element first in the
root and everything after the error dropped (Firefox returns a `parsererror` root in its own
namespace), and `parseXml` hands that document on. So `part.setXml(text)` then `getContents()` of a
malformed text unmarshals a truncated part without complaint: a settings part with a stray `<`
inside a tag kept its first child and lost the rest, and a save would have written that. The
editor's check before an Apply now finds the `parsererror` itself and refuses, so the editor does
not depend on a fix; `setXml`'s other callers in a browser do (a console script, an add-in).

Asked: `parseXml` throws when the document it gets back is a `parsererror` document (the root, or
the root's first element child, named `parsererror` in the XHTML or the Mozilla parser-error
namespace), with the parser's message, which carries the line and column in both browsers
("error on line 3 at column 19: ..."). Not scheduled.

*(Fixed 2026-09-28 for 0.2.1, at Jason's request. `parseXml` looks at the document it gets back and
throws a `Docx4JException`, `Malformed XML: <the parser's message>`, when the root or the root's
first element child is `parsererror` in the XHTML or the Mozilla parser-error namespace; for
Chromium the message is the text of its `div`, without the boilerplate `h3`s around it. The test
stands the browsers in through `Jsonix.DOM.use` with parsers returning what theirs return - Node's
xmldom throws on its own - and holds `part.getContents()` to refusing too, the part left
unmarshalled.)*

## 34. A request from the editor's E4.c: seeding the revision ids from a part the caller has read (2026-09-28)

**Requested by** `plutext/docx4j-ts-editor` (E4.c step C2, its `87d5bbd`), as a soft request, not
blocking. The editor's export takes every revision id it writes from the package's counter
(`new ChangeTracker(pkg, 'TrackAll').nextId()`, which since section 31 finding 1 shares one counter
per package). The editor imports the main document part into a model of its own, so the package
never unmarshals it, and `seedAnnotationIds()` - which must see every part's ids so that none is
reissued (section 28.2) - reads it privately a second time: 1.06 s on the editor's 255-page
document. The editor therefore seeds only when its edit layer holds a revision. Asked: a way to tell
the seed the highest id of a part the caller has already read.

**Implemented 2026-09-28 (unreleased), scheduled by Jason for 0.2.2.**
`pkg.noteAnnotationIds(part, highest)` raises the annotation-id floor to `highest` at once and
records the part as read for the bytes it holds now, the same record the seed keeps (section 31
finding 3): the seed skips it, and reads it afresh if its bytes are set again; once the part is
unmarshalled the counter's own scan covers it. It refuses a number that is not a non-negative
integer and a part of another package. The caller vouches for the number - one lower than the part's
highest id lets a new revision reuse an id - which is the price of not reading the part.
`tracking.test.mjs` holds it on the Word-made revisions fixture: the noted main part is not read by
the seed, the next id is above the noted one, and setting the part's bytes makes the seed read it.

**The number to vouch with (2026-09-28, the editor's follow-up, in 0.2.2).** The editor cannot vouch
for the main part's highest id from its own projection: its import notes revisions, move ranges and
bookmarks, but not comment ranges, a numbering `w:ins`, or anything inside content it keeps opaque.
`highestAnnotationId(tree)` - the walk the seed and the tracker use, over `MARKUP_TYPES`, the one id
space of ECMA-376 17.13.5.4 - is exactly that number, so the package index now exports both;
hand-copying the set would drift. Measured by the editor on its 255-page document: the walk 23 ms,
the note 0 ms, the seed after it 48 ms, against 1,060 ms for the seed alone. The test holds noting the
walk's number to the same floor as reading every part.

## 35. A request from the editor: tracked changes the engine does not list (2026-09-28)

*Asked by the editor (its ED-005 proposal 24, accepted by Jason 2026-09-28). **Implemented
2026-09-29, released in 0.3.0**, after checks 27 and 28 settled the design; see the note at the end.*

**What is missing.** `TrackedChangeTarget` covers run-level `w:ins` / `w:del` / `w:moveFrom` /
`w:moveTo`, paragraph marks, `w:rPrChange` on runs, `w:pPrChange`, table rows and groups of them
(section 29's fix F). Word has more revision markup, and none of it is listed by
`getTrackedChanges()` or resolved by `acceptAll()` / `rejectAll()`:

| Markup | Where | What it records |
|---|---|---|
| `w:sectPrChange` | the body's `w:sectPr`, and a paragraph's `w:pPr/w:sectPr` | the section's old properties |
| `w:tblPrChange` | `w:tblPr` | the table's old properties |
| `w:tblGridChange` | `w:tblGrid` | the old column widths |
| `w:trPrChange` | `w:trPr` | a row's old properties |
| `w:tcPrChange` | `w:tcPr` | a cell's old properties |
| `w:cellIns`, `w:cellDel` | `w:tcPr` | an inserted or deleted cell |
| `w:cellMerge` | `w:tcPr` | a vertical merge changed |
| `w:numberingChange` | `w:numPr` | a paragraph's old numbering (a legacy form) |
| `w:rPrChange` on a mark | `w:pPr/w:rPr` | the paragraph mark's old run properties |

Measured on main (dc77f6c): `revisions-word15.docx` holds 1 `w:sectPrChange`, 1 `w:tblPrChange`, 1
`w:tblGridChange` and 4 `w:tcPrChange` in `word/document.xml`; Word's check 18 `accept-all.docx`
and `reject-all.docx` hold none, and the engine's `acceptAll()` and `rejectAll()` leave all seven.
Word's reject put the section's recorded properties back (margins 1440 where the change made 720)
and its accept dropped the record, so those two files are the oracle for section, table, grid and
cell properties. How Office JS lists these is known for one kind: check 16 found it listing the
fixture's `w:sectPrChange` as one `Formatted` change whose text is the whole document.

**What the editor needs.** Each listed, with its author and date, in document order, and
`accept()` / `reject()` on each matching Word's files; the editor resolves them through the
engine's tree (`runOnTree`), one at a time and in its "all" commands. Until a release has them, the
editor lists them as "In Word only", without accept or reject, and its "all" commands report how
many they left.

**Proposed design.** New target kinds, each `Formatted` but for the cells:

- `sectionProperties`, `tableProperties`, `tableGrid`, `rowProperties`, `cellProperties`,
  `markProperties` (a mark's `w:rPrChange`), `numbering`: accept drops the record; reject puts the
  recorded properties back in place of the current ones, as `restorePPr` does for a paragraph
  (the grid's recorded `w:gridCol` widths, the section's recorded `w:sectPr` less its parts
  references, which are not recorded).
- `cell` (`w:cellIns` Added, `w:cellDel` Deleted, `w:cellMerge` Formatted): accepting an insertion
  or rejecting a deletion drops the marker; accepting a deletion or rejecting an insertion removes
  the cell; a merge's resolution is to be measured first.
- Where they list: a table's and a grid's with the table, before its rows; a row's and a cell's
  with the row and cell they are on; a section's where its `w:sectPr` stands. Formatting changes
  do not group (section 29, fix F). What Office JS reports as their `text` is unmeasured beyond
  check 16's section.
- Section 29's settle step (checks 24 and 26) would apply to them too: a record whose properties
  are back is no change. Unmeasured for these kinds.

**What needs Word first.** There is no Word-made case of `w:cellIns`, `w:cellDel`, `w:cellMerge`,
`w:numberingChange` or a mark's `w:rPrChange` in the fixtures. The editor reports that Word 2013 and
later generally refuse to track cell insertion and deletion, and neither Word used here wrote a
`w:numberingChange` for a list change (both wrote a `w:pPrChange`, checks 18 and 25): a check would
establish which of these current Word writes at all, and how it resolves them; kinds Word no longer
writes could be resolved on docx4j's reading alone. A second, Script Lab, check would ask how Office
JS lists table and cell property changes. *(Both are asked through Script Lab as `test/README.md`
check 27, written 2026-09-28 at Jason's request to do as much as possible that way: eleven cases
where Office JS makes one tracked table, cell, row, list or mark change and the markup Word writes is
recorded, and ten where each kind is written by hand and put in untracked; each then listed,
accepted and rejected one at a time and all at once. Only a section's properties cannot be changed
through Office JS; check 18's files cover them. The object model binds every kind: each of the ten
handwritten cases survives an unmarshal and marshal unchanged.)*

**Check 27, run 2026-09-28 (Word 16.0.20326.20158), through Script Lab.** What it settles:

| Question | Answer |
|---|---|
| What Word writes for a table or cell property change (alignment, width, style, a cell's shading, width or vertical alignment, a row's height) | Not one record but a set: a `w:tblPrChange`, a `w:tblGridChange` and a `w:tcPrChange` on every cell of the rows affected - every row for a table property or a width, the one row for a cell's shading or alignment or a row's height - recording the old value even where nothing changed. A width change records the old layout over a grid that merges the old and new column edges (widths 2000, 1152, 853, 1995, 304, 3152 for old edges 3152/6304/9456 and new 2000/4005/6000), the old cells spanning it (`w:gridSpan` 2, 3, 1). A row's alignment (following the table's) and its height get **no** `w:trPrChange`; a table style adds unrecorded `w:cnfStyle` to rows, cells and paragraphs. |
| How Office JS lists them | One `Formatted` change per table, its text the table's (`a1\tb1\tc1\r\n...`), or per row where only a row's cells changed (`a1\tb1\tc1\r\n`) - not one per record. |
| How Word resolves them (in the session, and from a file in check 18) | Accept drops every record. Reject puts the recorded table, grid (the merged grid collapsed back: 3152 x 3) and cells back, **and removes row properties no record holds**: the rows' `w:jc` (in check 18's saved file too), a row's `w:trHeight` and the `w:cnfStyle` (in the session). |
| Column added, deleted; cells merged | Added: the table change above plus a `w:ins` of the new cells' text, no `w:cellIns` - the insertions listed only once the table change is accepted, and reject all left the column, empty. Deleted and merged: **not tracked** (known issues, entry 2). |
| `w:cellIns`, `w:cellDel` (written, which Word no longer writes) | Listed `Added` / `Deleted`, text the row's. Accepting an insertion or rejecting a deletion drops the marker; accepting a deletion or rejecting an insertion removes the cell, the cell before it widened to span its grid column (`w:gridSpan` 2, `w:tcW` 6000). |
| `w:cellMerge` | Office JS cannot list it: `getTrackedChanges()` throws `GeneralException` (entry 3). |
| `w:numberingChange` | Word writes a `w:pPrChange` for a list change (as checks 18 and 25 found), and `insertOoxml` dropped a written `w:numberingChange` (entry 4). |
| A paragraph mark's `w:rPrChange` | Written by current Word: bold on a whole paragraph put a `w:rPrChange` on the run **and** on the mark. Listed as **one** `Formatted` change with the run's (`"Before.\r"`) - formatting changes that touch group too, at least a run with its mark; alone, a mark's lists as `"\r"`. Accept keeps the bold and drops the records; reject removes both. |
| A section break's `w:sectPrChange` | Listed `Formatted`, text the section's last paragraph with `\f` (`"The end of section one.\f"`). Accept drops the record; reject puts the recorded `w:sectPr` back. |

What `insertOoxml` does to table revisions (entry 4) means part B says nothing reliable about
`w:tblPrChange`, `w:tblGridChange`, `w:trPrChange` or `w:tcPrChange` in a file; for those the oracle
stays check 18's two files and part A.

**The design, revised.** One target per table for its property records - `tableProperties`, holding
the `w:tblPrChange`, the `w:tblGridChange` and every `w:tcPrChange` and `w:trPrChange` in it -
listed once, where the table stands, its text the table's where the table-level records differ from
the current properties, else the text of the rows whose records do; a group that holds no difference
at all is no change (checks 24 and 26's rule). Accept drops them all. Reject restores the table's
properties, its grid (collapsing a merged grid: grid columns that every row spans together become
one) and each cell's and row's recorded properties, and removes from a row without a record the
properties Word derives - its `w:jc`, measured from a file; `w:trHeight` and `w:cnfStyle`, measured in
the session only. `cell` for `w:cellIns` / `w:cellDel` as measured. `markProperties` for a mark's
`w:rPrChange`, grouping with the run formatting it touches, as Office JS grouped it; whether two
touching runs' `w:rPrChange` group as well is not yet measured, and until it is, runs stay one change
each. `sectionProperties` as measured, its text with `\f`. A `w:cellMerge` and a `w:numberingChange`,
which neither Word nor Office JS lists, are resolved without being listed: accept drops them, and
reject drops a `w:numberingChange` and puts a `w:cellMerge`'s original merge back (docx4j's reading,
unmeasured).

**Still open, for a later check if wanted:** row properties that exist before a table change (does
Word then write a `w:trPrChange`, and does reject keep them?); `w:trHeight` rejected from a saved file
rather than in the session; and two touching runs' formatting changes, one change or two. *(Asked
as `test/README.md` check 28, 2026-09-28, in one document the engine made:
`fixtures/revisions/check28/28-input.docx`.)*

**Check 28, run 2026-09-28, answered all three.** (1) Word writes a `w:trPrChange` for a row, when a
table changes, exactly where the row had properties of its own - its recorded `w:trPr` those
properties (an exact height and a header row; a no-break) - and none for a row that had none; rejecting
from the saved file gave each row its recorded properties back, and the row without a record none.
So a row in the change without a `w:trPrChange` had no properties before it, and reject clears it:
the rule the design above assumed for `w:jc`, now for all of a row's properties, from a file. (2) A
row's height set under tracking is removed by reject from the saved file too. (3) Two touching runs
whose formatting changed - bold put on an italic run and a plain one - are **one** change,
`Formatted "alpha beta"`, whatever each recorded; implemented the same day (section 29, fix F, whose
grouping now covers a run's `w:rPrChange`). The design's reject is therefore: the recorded table,
grid, rows and cells back; a row in the change (it has a `w:trPrChange` or a cell with a
`w:tcPrChange`) without a record cleared of its properties; a row outside the change untouched.

**Cost.** About a day and a half for the kinds check 18 covers, with their tests against its two
files; half a day more, after the Word check, for the cell kinds, the legacy numbering form and
the mark's run properties.

**Implemented 2026-09-29.** New target kinds, all `Formatted` but for the cells:
`tableProperties` - one per table, holding its `w:tblPrChange`, `w:tblGridChange`,
`w:tblPrExChange` and every `w:trPrChange` and `w:tcPrChange`, listed where the table stands, its text
the table's (cells a tab apart, each row ended by `\r\n`) where the table's own properties or grid
changed, else the changed rows', and not listed when its records change nothing; `cell` for
`w:cellIns` (Added) and `w:cellDel` (Deleted), its text the row's; `markProperties` for a mark's
`w:rPrChange`, a piece of kind `format` that groups with the runs' (text `\r`); and
`sectionProperties`, at a paragraph's section break (text the section's paragraphs, then `\f`) and
for the body's last section (listed last). The table logic is `tableRevisions.mts`: accept drops the
records; reject puts the table's properties, grid, and each changed row's and cell's back, clears a
changed row without a record (check 28), and collapses a merged grid (grid columns that no row keeps
apart become one, the spans counted again). A cell rejected in or accepted out goes, the cell before it
(else after) spanning its column. A section's reject lays the recorded properties over the section,
the rest left, a pitch-0 `w:docGrid` standing for none - Word's own record holds only what changed
(check 18's `w:pgMar` and `w:docGrid`), which a first, replacing, version got wrong. `acceptAll()` and
`rejectAll()` also resolve what is never listed - a `w:cellMerge` (a reject giving back the recorded
merge, docx4j's reading), a `w:numberingChange` (dropped either way) and records that change nothing.
Not done: Office JS hid a table's inner insertions while its formatting change was pending (check 27,
add-column), where the engine lists both; a paragraph's `w:cnfStyle`, which Word removed rejecting a
style in the session only, is left. `tracking.test.mjs` holds accept all and reject all of check 18's
and check 28's documents - tables and sections - to Word's saved files, the listing to Office JS's
(check 28's three changes), and each kind to check 27's answers; the three tests fail on the code
before this.

## 36. A request from the editor's E4.e: a comment's entry for markers the caller placed (2026-09-29)

*Asked by the editor (its ED-005 proposal 30, accepted by Jason 2026-09-29). **Implemented
2026-09-29, released in 0.3.0**, scheduled by Jason ahead of section 35 and the release; see the note at the
end.*

**1. `addCommentEntry`.** The editor places a new comment's markers itself when it exports: a
selection may span paragraphs, and `Range.insertComment` anchors inside one (its markers go around
the range in `range.paragraph`). It needs what `Comment.mts`'s private `addComment` does, without
the markers: the `w:comment` with the caller's id, author, initials, date and paragraphs (the first
with a `w14:paraId`); its `w15:commentEx` (`w15:done="0"`, `w15:paraIdParent` for a reply); its
`w16cid:commentId` where that part exists and its `w16cex:commentExtensible` where that one does; and
the author's `w15:person`. Proposed: `await addCommentEntry(body, { id, content, author?, initials?,
date?, parent? }): Promise<Comment>` - exported beside `insertComment`, creating the comment parts
as `insertComment` does, refusing an id as `insertComment`'s `options.id` does, and writing the date
by section 29's rule for comments (`w:date` on the local wall clock, `w16cex:dateUtc` the date given).
Until a release has it the editor carries a copy of 0.2.2's `addComment` (its UPSTREAM-11), whose
dates are UTC, and drops it when it has the public form.

**2. A comment on an empty range: Word writes its range markers too.** Measured by Jason in Word
2026-09-29, relayed by the editor: a comment made at a caret (in the spaces before a paragraph's
first word, which Word anchored at the paragraph's start) got a `w:commentRangeStart` and a
`w:commentRangeEnd` with nothing between them, then its reference run; a second comment made the same
way nested inside the first - `commentRangeStart 0, commentRangeStart 1, commentRangeEnd 1,
reference run 1, commentRangeEnd 0, reference run 0`, then the text - and each reference run's
`w:rPr` was `w:rStyle CommentReference` with the text's `w:sz`. The engine writes the reference run
alone (`placeAround` when nothing is covered), and a second comment's after the first's:
`reference 0, reference 1, text` (measured on main, 2026-09-29). Proposed: markers and reference run
at the caret, a later comment at the same place nested inside the earlier, and the reference run
taking the text's run properties with the `CommentReference` style. The editor writes empty ranges
Word's way already, held to that XML.

**3. For an Office JS parity note.** At a caret, Word's New Comment covers a word: inside a word,
that word; between words, the word after the caret when the caret touches it, else the word before,
however many spaces lie between. That is Word's own command; what Office JS's `insertComment` does
on an empty range has not been measured (a Script Lab check would say), so the engine keeps
anchoring at the caret.

**Cost.** Half a day for `addCommentEntry`, which is `addComment` made public with its tests; two or
three hours for the empty range's markers, nesting and the reference run's properties, with a test
held to the XML above (Jason's saved file would make a better oracle, if there is one).

**Implemented 2026-09-29.** `addCommentEntry(body, { id, content, author?, initials?, date?, parent? })`
is exported with the content API (and `CommentEntry`, its argument): the private `addComment` behind
`insertComment`, after the content is checked and the parts created, with the id refused only when
the comments part has it - markers naming it are the caller's. An empty range now gets
`w:commentRangeStart`, `w:commentRangeEnd` and the reference run at the caret, a later comment at the
same place going in right after the starts of those whose ends are there too, so that it nests; the
reference run is the adjacent text's run properties (less any `w:rPrChange`) with the
`CommentReference` style. A reference run for a range over text, and a reply's, keep the style alone,
which is unmeasured. `comments.test.mjs` holds the empty range to the XML Jason's Word wrote, as the
editor relayed it, and `addCommentEntry` to two paragraphs' markers, a reply, the id checks and
Word's own document's w16cid and w16cex parts; the three tests fail on the code before this.

## 37. The editor's findings on 0.3.0 (2026-09-29)

*The editor upgraded to 0.3.0 the same day (its ED-005 section 12.26): every known difference its
agreement suite held against the engine now agrees, but for one finding; one request; one note.
Items 1 and 2 **implemented 2026-09-29, unreleased**. Item 4, a second finding from its E4.f step F3
(its ED-005 section 12.27 item 6), and items 5 and 6, found while fixing it, the same day, unreleased.
Item 7, what check 30 measured on 2026-09-30 and the change it made, the same day, with check 31's rows on 2026-10-01. All released in 0.3.1 (2026-10-02).*

**1. A tracked replacement inside another author's insertion nested the new `w:ins` in it.** Replacing
"An" at the start of Jason Harrop's "An insertion" in `tracked-changes.docx`, as Author C, wrote
`<w:ins Jason><w:del C>An</w:del><w:ins C>W</w:ins> insertion</w:ins>`. Word splits an insertion around
anything typed in it (check 21), so the replacement's deletion stays in the first half and the new
text goes between the halves: `<w:ins Jason><w:del C>An</w:del></w:ins><w:ins C>W</w:ins><w:ins
Jason> insertion</w:ins>`. Fix A covered text typed into a revision, but a replacement takes another
path: its new text goes after its own `w:del` (the "anchor"), and that deletion sat in Jason's
insertion. The anchor now carries the revision its deletion is directly in, and the new text goes
after the deletion with that revision split around it - a new `w:id` for the second half - or just
after the revision when the deletion ends it (check 21b's rule for text typed at an insertion's end).
The split is one helper now, shared with fix A. With tracking off 0.3.0 already agreed with Word.

**2. `styles.ensure` can splice the comment styles.** The editor adds `CommentText` and
`CommentReference` when a comment is made, so that a room has them before anyone saves; `ensure`
could not produce them - docx4j's default styles carry neither - and the engine added them only when
it created the comment parts. The two definitions are one now (`src/parts/wml/commentStyles.mts`):
the comment parts add them from it, and `ensure` splices from it after docx4j's defaults and the nine
it comments out. This was the last piece of the editor's copy of the comment code.

**3. A settled change leaves `w16du` declared.** With tracking on, removing a link whose look came
from a tracked change leaves no `w:rPrChange`, rightly (check 24), but the `w16du` the tracker put in
the root's `mc:Ignorable` when it wrote the change stays. Left as it is: an ignorable namespace
declared and unused is harmless, and Word's own documents list `w16du` in every part's root whether
any attribute uses it or not; taking it out would mean scanning the part after every settle.

**4. Content inserted under tracking was tracked only at its top level.** `Body.insertElement` (and so
`insertXml`, `insertOoxml` of blocks, `insertParagraph` with markup) marked each inserted paragraph's
mark and wrapped the runs directly in it, and marked each inserted table's rows, and nothing else:
runs in a `w:hyperlink`, an inline `w:sdt`'s content, a `w:fldSimple`, a smart tag or custom XML stayed
plain, and so did a block `w:sdt`'s paragraphs, a row inside a row-level `w:sdt`, and a cell's nested
table or block control. Rejecting the insertion left all of that behind, and the listing did not show
it. Everything inserted is walked now (`trackInsertedBlocks` in `tracking.mts`, which `Table`'s row
insertion uses too): every paragraph's mark, every table's rows at any depth, every run in a `w:ins`,
the `w:ins` going inside a run-level holder rather than around it. A hyperlink or a simple field cannot
be in a `w:ins` at all (`CT_RunTrackChange` holds `EG_ContentRunContent` only), so there the schema
decides. An inline content control, a smart tag or custom XML can be in one, so wrapping the holder
would be valid too; which Word writes was not measured then (the editor's report of Word's form held
for the hyperlink and the field only, as it corrected the same day), and item 7 has the answer.
A run already in a revision - incoming markup with its own - is left
as it came. The editor works around it until a release has this.

**5. `insertOoxml` into a paragraph was not tracked at all.** A single incoming paragraph merged at a
paragraph's start or end, or at a range (`Paragraph.insertOoxml` 'Start'/'End', `Range.insertOoxml`),
goes through `Paragraph.insertItemsAt`, which did not look at tracking: its runs went in plain, and
inside another's insertion if they landed there. With tracking on they are an insertion now, wrapped
as item 4 wraps them and placed as typed text is (fix A) - beside another's revision, or between its
halves with a new `w:id` for the second, never in it; the placement is one helper, shared with typing.

**6. A table whose last row went stayed, with no rows.** Rejecting every inserted row of a table, or
accepting every deleted one, took the rows away and left `<w:tbl>` with its properties and grid only.
A table has no revision of its own: one whose rows were all inserted was inserted, and one whose rows
were all deleted was deleted. The row's change now knows its table, which goes with its last row. Two
tests pinned the empty table (`rowCount` 0 after accepting a whole table's deletion); they now expect
no table.

**7. What Word writes for an inserted content control, custom XML element or smart tag, and what
rejecting leaves (check 30, run 2026-09-30).** Rejecting item 4's insertion removed every run, mark and
row, but left a `w:hyperlink`, `w:fldSimple`, inline `w:sdt`, smart tag or custom XML element that
held only inserted runs, empty, and a block control holding an empty paragraph. Whether the holder was
inserted or only its content was could not be told from the markup - a control that was there before,
typed into under tracking, holds only an insertion too, and must stay - so `test/README.md` check 30
asked Word. Its answers, in full there:

- Word marks a content control it inserts under tracking **as itself inserted**, with
  `w:customXmlInsRangeStart` / `w:customXmlInsRangeEnd`: one start before the `w:sdt` whose end is the
  first item of `w:sdtContent`, and a second start the last item of `w:sdtContent` whose end follows
  the `w:sdt`; the runs' `w:ins` inside, where item 4 put it. Inline and block alike. Rejecting removes
  the control. A control typed into that was there before has **no markers**, and rejecting keeps it,
  emptied. So the markers are the distinction, and Word's own.
- A **smart tag** goes into the `w:ins` beside the runs, its own runs plain, and rejecting removes it;
  given item 4's form (the `w:ins` inside the tag), Word rewrote it into its own.
- A **hyperlink** or a **field** has no form of its own: Word puts both into the one `w:ins` as
  HYPERLINK / complex field runs (`w:fldChar`), which is why its `insertOoxml` turns a `w:anchor`
  hyperlink into a field. Given item 4's form, Word left an **empty** `w:hyperlink` and an **empty**
  PAGE field on reject - the engine's answer.
- `insertOoxml` dropped a `w:customXml` element, so Word's form for one is not measured; the markers
  are named for it, and the engine treats it as a control.
- A table with the paragraph before it, whose mark was inserted, all goes, on both sides.

The engine now writes Word's forms. `markHolderInserted` (`tracking.mts`) puts the two marker pairs
around and inside a content control or custom XML element that `Body.insertElement`,
`Paragraph.insertItemsAt` (`insertOoxml` into a paragraph) or `Table.addRows` inserts, at block and
run level, with the ids in document order as Word's are; and `Range`, `Paragraph` and
`Body.insertContentControl` put them around a new control under tracking, a new control over text in
an insertion going **between the insertion's halves** with the text in a `w:ins` of its own inside it
(Word's inserted-text-wrapped form; the halves are split as typing splits them). `wrapInsertedRuns`
puts a smart tag into the `w:ins` with the runs. Row- and cell-level controls are walked through to
their rows and cells and not marked (unmeasured, and `trackInsertedTable` sees rows, not their
holders). `TrackedChange` has a `holder` target: the pattern of four markers around one element,
listed as an `Added` piece where the element stands, grouping with the insertions around and inside
it (Word lists an inserted block control with the paragraphs before and after it as one change, and
the engine's markup as three), text `''` since the pieces inside carry it. Rejecting the piece takes
the element away and puts its content in its place - nothing, for content inserted with it; the
text, for text that was there and was wrapped (the markers' own meaning; not measured in Word) -
and accepting takes the markers away. Markers in any other arrangement list nothing and are swept by
`acceptAll` / `rejectAll`. Word's own markup, read in, lists and resolves the same way. A piece listed
inside a holder that is unwrapped before it is resolved is still found: `remove` and `joinWithNext`
look the element up by its `PARENT` when the list they were given no longer holds it.

Found on the way: an **empty run-level control** reported its range at offset 0, so `insertText`
into one (`ContentControl.insertText`, any location) put the text at the paragraph's start, outside
the control. It is placed at the end of the text before the control now, and text goes into the
control's content as a run (in a `w:ins` under tracking, before the control's trailing marker).

The listing follows what part C measured too (the editor's E4.g question, 2026-09-30: its
`review-for-word.docx` has one author's insertion running into a `w:hyperlink` and out, and Word's
Reviewing Pane listed the link's text apart): Office JS gave **three** changes for one author's
`w:ins` before, inside and after a `w:hyperlink`, a `w:fldSimple` and an inline `w:sdt` without the
markers, and **one** over an inserted control with them and over Word's own one-`w:ins` forms; and
(check 32, Word 16.0.20430) **one** across a plain run holding only a comment reference between two
`w:ins`, so a run with no text keeps nothing apart. So a
run holder that is not itself an insertion now keeps the insertions inside it apart from those
outside (`tokensOfRunLevel`), and an inserted control does not. Fix F's rule, touching pieces of one
kind and author are one change, stands; a holder boundary is not touching. A smart tag in Word's form
sits inside the `w:ins`, so no boundary arises; a smart tag or custom XML element holding its own
`w:ins` is treated as a holder (unmeasured: Word rewrote the one and dropped the other).

Tables (check 31, run 2026-10-01, at Jason's word after check 30 showed its one-row `table` and
`nested-table` cases as one change with the paragraphs around them): Office JS lists an inserted
three-row table between two inserted paragraphs as **one** change, the table alone as one, two
tables with a paragraph between as one, rows added to a table that was there as one change per
touching run of them, a row added at the end with a paragraph typed after the table as one, and
another author's row between as a break. So a row is a piece like any other: touching pieces of one
kind and author are one change, and neither a table nor a row is a boundary. The engine's listing
now groups a `row` change with the rows and the inserted text touching it (`groupable`, and
`Body.getTrackedChanges` no longer puts a `BREAK` around a table or after a row that is a revision;
a table's property records stay a change of their own, section 35), and a row's text is Office JS's:
its cells with a tab between, then `\r\n`, a nested table's rows each with their own (check 30's
"nested\r\nouter cell\r\n"). Two deleted rows of one table are one change now, where they were two.
The editor lists rows apart and follows. Two things Office JS did that are not followed: it left
Author B's row, inserted between Author A's two, out of the listing altogether (known issue 7), and
its `insertParagraph('Before')` on a table under tracking left the new paragraph's mark plain
(known issue 8), which is why that case listed as two.

What is left as it was: an emptied hyperlink or simple field stays after a reject, as Word leaves
the engine's form; and `insertOoxml` into Word merges the last inserted paragraph's mark with the
target's, so the `w:pPr/w:rPr/w:ins` the engine writes on it is lost there (Word's doing, seen in
every Part C case).

`tracking.test.mjs` holds the replacement at the start, in the middle and at the end of another's
insertion; `comments.test.mjs` holds `ensure` of the two styles, and a comment made afterwards finding
them. Both tests fail on the code before this. For items 4 to 6, `tracking.test.mjs` inserts a paragraph
with a link, an inline control and a field, a block control, and a table with a nested one, and checks
that nothing of it is outside a `w:ins`, that rejecting leaves none of its text and no table, and that
accepting keeps all of it with no revision; and it merges a paragraph with a link into another, and a
run into another author's insertion. Each fails on the code before it. For item 7 it holds the
markers around an inserted inline control, block control and custom XML element (ids and order as
Word writes them), the smart tag in the `w:ins`, one change listed across a block control, the
control gone on reject and kept without markers on accept; an existing control typed into, kept and
emptied on reject, the text inside it; a new control empty, over inserted text (between the
insertion's halves) and over text that was there (reject leaves the text), and a paragraph wrapped in
a block control; and Word's own check 30 markup read in, listed as one change, rejected away and
accepted clean, with a stray marker pair left alone by the listing and swept by reject all.

## 38. The editor's E4.g measurements in Word 2010 and Word 15 (2026-09-30)

*Three findings the editor sent on 2026-09-30, measured by Jason in Word 2010 and Word 15 on the
editor's `measure-base.docx` (its `packages/editor-model/test/fixtures/build/measure-base.mjs`; the
saves `measure-word2010.docx` and `measure-word15.docx` in its `fixtures/review/`, also in the shared
`M4600-Main/word-session/` and `Office 2013/word-session/`; its ED-005 section 9.2 item 2). The
first two are verified here against `measure-word15.docx`'s `document.xml`. All three
**implemented 2026-09-30, corrected and extended by check 32 on 2026-10-02, released in 0.3.1 the same day.***

**1. A comment on part of a pending insertion keeps its anchor narrow.** With one word, "monthly",
selected inside Claude's pending insertion "The tenant pays rent monthly in advance." and a comment
added, both Words wrote the range start **inside** the `w:ins`, closed the `w:ins` at the range's
end, put the end marker and the plain reference run after it, and opened a second `w:ins`, same
author and date, new id, for the rest:

```xml
<w:ins w:id="1" w:author="Claude" ...><w:r><w:t xml:space="preserve">The tenant pays rent </w:t></w:r>
<w:commentRangeStart w:id="2"/><w:r><w:t>monthly</w:t></w:r></w:ins><w:commentRangeEnd w:id="2"/>
<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="2"/></w:r>
<w:ins w:id="3" w:author="Claude" ...><w:r><w:t xml:space="preserve"> in advance.</w:t></w:r></w:ins>
```

Section 13's rule put both markers outside the revision, so that a comment made under tracking is
no insertion of its own; the cost was that a comment on part of an insertion widened to the whole of
it, which the editor's companion had come to warn its agent about (ED-005 section 12.29 item 3).
Word shows the reference can stay out of the insertion with the anchor narrow. `placeAround`
(`Comment.mts`) now writes Word's form when the commented text is in an insertion: the start inside
the `w:ins` before the first commented run, the `w:ins` split after the last (`Paragraph.splitHolderAround`,
the second half a new id) with the end marker and the reference run between the halves, or after the
`w:ins` when the range ends with it. A deletion keeps the markers outside (unmeasured), and so does a
move (its halves are not to be split). The listing then shows the insertion as two changes, split at
the plain reference run, which is how Word's pane lists it (the editor's item 3, Word agreeing).
**Corrected by check 32 (run 2026-10-02) and the editor's finding the same day:** what Word does
with a comment whose text goes depends on where its markers were. With the range start **inside** the
`w:ins` (Word's form, which the engine writes since this item) current Word (16.0.20430) removed the
comment - markers, reference run and entry, the comments part gone when it was the last - on
rejecting the insertion, rejecting all, and accepting a deletion in the same shape. With the markers
**outside** the revision (the engine's form before this item, and so every file 0.3.0 wrote), Word 2010
and Word 15, rejecting all in the editor's `review-for-word.docx`, **kept** the comment: its reference
run alone at the start of the joined paragraph, the range markers dropped, the entry kept (the
editor's `-word2010-rejected` and `-word15-rejected` saves, verified here). The engine does both
(`removeRevision`): a comment whose start came out of the revision with no text left in its range is
removed - the markers and the reference at once, the entries from the parts, replies included, when
the comments are next read or the package is saved (`WordprocessingMLPackage.pendingCommentRemovals`,
flushed by `commentsOf` and `saveTo`) - and one whose markers lay outside keeps its reference and its
entry, the range markers dropped. Current Word on the outside form, and the older Words on the inside
one, are not measured; a comment keeping some text beyond the revision keeps its markers (not
measured). Accepting the insertion, or rejecting the deletion, leaves the comment on its word, as Word
does. Until the run the engine kept the markers in both forms, the comment collapsed where its text
was. **Superseded for the outside form by section 54 (2026-10-21):** Word 365 removes that comment
whole too, and so does the engine since.

**2. Deleting a heading's paragraph mark gives the next paragraph the heading's properties.** Word
15, at Delete at the end of a Heading 2 paragraph followed by a Normal one with tracking on, marked
the heading's mark deleted and wrote on the next paragraph `<w:pPr><w:pStyle w:val="Heading2"/>
<w:pPrChange ...><w:pPr/></w:pPrChange></w:pPr>`: the joined line is a heading throughout in No
Markup, and the record holds the paragraph's own (empty) properties. The Delete counterpart of check
29's Enter; check 22's deleted marks were all between paragraphs of the same properties, which record
nothing. **Withdrawn from the engine on 2026-10-02, after 0.3.1:** `Paragraph.delete()` had been made
to carry the properties the same way, but it deletes the whole paragraph, text and mark - the engine's
only mark deletion, a `Range` being within one paragraph (section 7) - and what Word writes for a
whole paragraph deleted is not measured (`test/README.md` check 33, written the same day). The
editor found the carry turning an agent's heading into body text: its edit tool puts new blocks in
after a paragraph and then deletes it, so the deleted paragraph's `w:pPr` went onto the agent's new
first block with a `w:pPrChange` recording the block's own, and Accept All made the heading Normal
(its ED-005 section 12.50, UPSTREAM-18). **Check 33 (run 2026-10-02, current Word) answered the
same day: Word carries nothing for a whole paragraph deleted** - the next paragraph untouched, no
`w:pPrChange`, and body text after Accept All - so the withdrawal is Word's rule for the only mark
deletion the engine has, and the carry is the mark-alone case's, which it would take only if a
mark-alone deletion were ever added. The deleted paragraphs of a deleted row (`markDeletedInPlace`)
were never changed. The engine's accept of a deleted mark gives the surviving paragraph the next
one's `w:pPr`, as before.

**3. Ctrl+L with tracking off removes a direct `w:jc` the style already gives.** On a paragraph
centred by direct formatting whose style is left-aligned, both Words removed the `w:jc` and left no
`w:pPr`, as with tracking on (check 26). Section 29's TODO is half answered: the alignment setter now
drops the `w:jc` when the value asked for is what the paragraph resolves to without one
(`inheritedAlignment`; measured for left over a left-aligned style, taken to hold for any value), and
writes it otherwise; without a `PropertyResolver` it is written as asked. The editor writes
`w:jc="left"` and will follow. Decrease Indent with tracking off, and the left-indent setter's
`w:ind w:left="0"`, stay as they were, unmeasured.

**4. Text put before a range on a link goes into the link (check 32, case B).** Office JS's
`range.insertText('z', 'Before')` on a link's text went inside the link, as `'After'` did; the engine
put it outside at the link's start, since text at an offset joined the run ending there.
`Range.insertText('Before')` and `('Start')` now join the run the range starts in (`Paragraph.splice`'s
`prefer`), tracked or not; `Paragraph.insertText` and a range ending where the link starts are as they
were. Typing at a link's start or end in Word goes outside the link (the editor's caret, not the
engine's); inside it, a `w:ins` inside the holder, as the engine writes. Word serialises a link holding
pending insertions as a HYPERLINK field, even at save.

Also from the editor's run of 0.3.1 (its ED-005 section 12.50): with tracking off,
`paragraph.alignment = 'Left'` over a left-aligned style left an empty `<w:pPr/>` behind where the
`w:jc` had been; the setter prunes it now, as the tracked settle already did.

`tracking.test.mjs` holds the four: the comment on "monthly" in Word's form, on a whole insertion,
removed by reject all and by an accepted deletion with the entry flushed on read and on save, kept
by accept all and by a rejected deletion, and kept where its range reaches beyond the revision; and
the three insertions into a link, tracked and plain; the Heading 2 deleted before a Normal paragraph, the
record, accept and reject, and the same-properties case recording nothing; and the alignment set
centred then left with tracking off, leaving no `w:jc`, and right written. Each fails on the code
before it.

## 39. Mapping takes the node's value (Word check 34, 2026-10-03)

*The editor's request of 2026-10-03, at Jason's word, for its Data tab's "bind": what Word writes
when a plain text control is created already mapped to a custom XML node, and which side wins when
a control holding text is mapped. `test/README.md` check 34, run the same day; **implemented
2026-10-03, released in 0.3.2**.*

What Word's XML Mapping Pane does (part 1, in full in the check): a run-level plain text control at
a caret, a block-level one in an empty paragraph, the selected text replaced by the node's value
over a selection - across two paragraphs the first paragraph's part only, not refused; with a
picture, the picture kept and pushed to the paragraph's end; inside an existing control, a new one
nested - the placeholder for an empty node, and under tracking the control marked inserted (check
30's markers) with the selection deleted and the value inserted inside it. The binding is the
canonical path (`/data[1]/name[1]`, `w:prefixMappings=""`), with `<w:text/>` and Word's default
placeholder `w:docPart`.

What mapping does to a control's text (part 2): Office JS has `ContentControl.xmlMapping` with the
members this package's `XmlMapping` has, and its `setMapping` **puts the node's value into the
control** - "quick brown" became "Ann", as did an empty control, the part unchanged - and the pane's
Map to Selected Content Control does the same. This package's `setMapping` and `setMappingByNode`
wrote the binding and moved no value, leaving the two apart until `applyBindings`; they now apply the
binding to the control as they write it (`applyBindingTo`, the per-control half of `applyBindings`),
so a control's text is the node's once mapped, whatever it held. A path that selects nothing still
returns false and changes nothing. Office JS binds with the XPath as given and the first part the
path selects in, as `setMapping` here already did; the canonical form is `setMappingByNode`'s.

Not changed: `Range.insertContentControl` keeps the selected runs; the editor composes "insert and
map" from the two, and gets Word's replacement from the mapping. `customxml.test.mjs` holds the
mapping over text, at a caret, over the value already, to an empty node (the placeholder), to a
missing node (false, untouched) and by node.

## 40. Requests from the editor after Word check 35 (2026-10-03)

*Asked by the editor (its ED-005 section 12.58), from `test/README.md` check 35, parts 1 and 2,
run by Jason in current Word and Word 2010 the same day. **Implemented 2026-10-04, released in
0.3.2** (the note after the three items).*

1. **A rich text control is mapped with `w15:dataBinding`.** Word's XML Mapping Pane maps a rich
   text control that way (1a to 1d). A rich text control bound with `w:dataBinding` is plain text to
   Word 15 and Word 2010 alike: shown from its node on open, given `<w:text/>` on saving, and an edit
   written back as text (1f). `XmlMapping.setMapping` and `setMappingByNode` write `w:dataBinding`
   on any control, rich text included, so a rich text control the engine maps becomes a plain text
   control in Word. Asked: on a rich text control, write `w15:dataBinding`. `XmlMapping.dataBinding`
   already reads both.
   - Word puts the node's text into the control on mapping, as for plain text.
   - An edit writes the control's content into the node as escaped Flat OPC, a whole `pkg:package`.
   - `applyBindingTo` skips an explicit `w:richText` but fills an untyped control with the node's
     text. Asked as well: never put a node's Flat OPC into a control as text. Word 2010 does, in
     the inert plain text control Word 15 nests (1e), and shows the package as raw XML.
2. **`w15` is not declared ignorable.** `Paragraph.insertContentControl('RepeatingSection')` on a
   created package writes `w15:repeatingSection` with `xmlns:w15` declared but no `mc:Ignorable`.
   Word 2010 knows no `w15`, and opens a part with it only when the prefix is ignorable, as Word 15's
   own files declare it. The editor's save now declares it (its `exportedSdtPr`), and Word 2010
   opened its file and dropped the `w15` elements on saving (`35e-word2010.docx`). The engine's
   tracker already declares `w16du` this way (0.3.0). Asked: the same for any `w15` element the
   engine writes. That covers the repeating section and its item, `w15:appearance`, `w15:color` and
   `w15:dataBinding` (item 1).
3. **No `PlaceholderText` style.** The engine writes placeholder runs in `PlaceholderText`
   (`PLACEHOLDER_STYLE`, `bindings.mts`), and so does the editor. `styles.ensure('PlaceholderText')`
   throws: "No definition to splice for the style PlaceholderText". A document made by the engine
   has none, and Word 2010 drops a `w:rStyle` naming a style the part lacks when it saves. The
   editor's placeholder runs lost it in `35e-word2010.docx`. Current Word's definition, from
   `35a-word15.docx`:

   ```xml
   <w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="666666"/></w:rPr></w:style>
   ```

   Asked: carry it among the definitions `styles.ensure` splices, and ensure it wherever the engine
   writes a placeholder. The editor would then ensure it at save when a placeholder is in the
   document.

   **Word 365 does the same, on opening** (docx4j CR-063 section 17, check 65c, run by Jason 2026-10-25; docx4j-25's
   report, docx4j `7b6b82e57`, local). docx4j's template was built in code, and its main styles part lacked
   Placeholder Text. Opened in Word 365:
   - Word dropped the `w:rStyle` from every placeholder run docx4j had written, and drew the runs black. Its save
     after opening holds them with no `w:rPr`.
   - Placeholders Word made in the same file were grey. Word added Placeholder Text to the main styles part when it wrote
     them, with the definition above.
   - The glossary entries kept the style, since the glossary has its own styles part.

   This package already prevents it: every placeholder run it writes requires Placeholder Text, ensured on save with
   Default Paragraph Font, its `basedOn`. The routes are `setBoundContent(…, true)`: `showPlaceholder`, the binding
   pass's empty value, `insertContentControl` on an empty range, and an emptied Word's-form control. Probed at
   `b12e0c5` on a styles part lacking both. docx4j's D10 (a) proposed the same for docx4j. Jason decided it there, and
   docx4j implemented it as `72f1c489b` (local): `PlaceholderEntries.ensurePlaceholderStyle`, called by every binder
   where a placeholder run is written, of any kind.

   One difference stays, at an empty picture value:
   - docx4j's XSLT binder writes no run (its `sdtContent` is left empty), and its NonXSLT and StAX binders write the
     placeholder run;
   - this package leaves the control as it is, its picture kept (CR-005 section 9), and writes no placeholder run.

**Implemented 2026-10-04** (at Jason's word; `customxml.test.mjs` holds a test per item).

1. `XmlMapping.setMapping` and `setMappingByNode` write `w15:dataBinding` where `usesW15` says so:
   on a rich text control, which is one with `w:richText` or with no kind element, and on a
   repeating section, where Word 2013 writes it too. Every other kind keeps `w:dataBinding`. A
   binding in the other element is replaced where it stood, so a rich text control bound with
   `w:dataBinding` by 0.3.1 is put right by mapping it again, and `delete()` removes both forms.
   `applyBindingTo` returns false for a node whose value is a Flat OPC package (`holdsFlatOpc`: the
   value starts with a `package` element and names the `xmlPackage` namespace), whatever the
   control's kind, and `updateFromControl` does not write a control's text over such a node. The
   test runs both directions over Word's own `35a-word15.docx`, whose `name` node holds the package
   and whose nested plain text control (1e) is the one Word 2010 fills with it.
   - Not done: putting the package into the rich text control as content, which is what Word shows.
     `insertOoxml` could carry it; nobody has asked.
   - Not changed: a control with an explicit `w:richText` is still skipped in both directions, so
     mapping one writes the binding and moves no text. An untyped one takes the node's text, as
     1a did in Word. An edit to a mapped rich text control still writes its text to the node, not
     Flat OPC.
   - `scripts/make-check35-input.mjs` made 1f with `setMapping`; run again it would now write
     `w15:dataBinding` there. The committed `35-input.docx` is the input Word was given.
2. `declareIgnorable(part, prefix)` in `tracking.mts` is `declareDateUtc` generalised. It is called
   for `w15` by `ContentControl.putProperty` when the element is a `w15` one (`appearance`,
   `color`, `w15:dataBinding`) and by the three `insertContentControl`s when the new `w:sdtPr`
   holds one (`declareSdtExtensions`: the repeating section and its item). A created package then
   has `xmlns:w15` and `mc:Ignorable="w15"` on `w:document`, beside `w16du` when tracking wrote
   that. Not covered: `w15` content a caller brings through `insertOoxml` or `insertXml`, and
   `w14:checkbox`, which Word 2010 knows.
3. `placeholderStyle()` (`parts/wml/placeholderStyle.mts`) is Word's definition above, among the
   definitions `styles.ensure` splices. `ContentControl.setBoundContent` asks the package for it
   (`requireStyles`, as a new hyperlink asks for `Hyperlink`) whenever it writes a placeholder,
   which covers `applyBindings`, a mapping to an empty node and the `placeholderText` setter. The
   style is spliced when the package is saved; `await pkg.styles.ensure('PlaceholderText')` has it
   at once. A document that already defines it keeps its styles part byte for byte.

**Word check 36 (2026-10-04) confirms item 2's premise.** Word 2010 refuses a document whose
`w15:appearance` is not declared ignorable (an error at the element, no repair offered) and opens its
declared twin; an undeclared `w16du:dateUtc` attribute it tolerates. `test/README.md` check 36. The
part of item 2 left uncovered, content a caller brings through `insertOoxml` or `insertXml`, can
therefore write a file Word 2010 cannot open. It is asked of the objects package as its CR-008
section 8, which fixes it for every writer; nothing is patched here meanwhile.

**Closed by `@docx4j/generated-objects-ts` 0.3.1 (2026-10-04),** which carries CR-008: the marshaller
lists every Office extension namespace a part uses. The range here is `^0.3.1`. Verified against the
checkout, the committed `eb2a5e0` and then the published tarball: the suite, and every XML part of
the 183 fixture packages after a full unmarshal and save, 2849 parts, of which the only two that
differ from 0.3.0 are check 36's undeclared files, now declared. `customxml.test.mjs` holds the
inserted element and attribute. The engine's own `declareIgnorable` calls are kept: they say what
each writer intends, and a prefix already listed is not listed again.

## 41. Word's built-in styles in `styles.ensure` (2026-10-06)

*Asked by the editor (its ED-005 section 12.66, UPSTREAM-20), for Markdown pasted or opened and for a
paste from Word. **Implemented 2026-10-09** at Jason's word, released in 0.4.0; the note at the end.*

`pkg.styles.ensure(ids)` splices from docx4j's default styles, the nine commented out of them, the
two comment styles and `PlaceholderText` (sections 22.2, 37 and 40). Word's other built-ins throw
"No definition to splice". The editor names some of them:

- **Markdown** (the agent's `edit` and `insert`, and since ED-005 section 12.66 paste and Open of a
  `.md` file): `##### ` and `###### ` headings (`Heading5`, `Heading6`); inline code and a code
  block, in the styles Word gives HTML's `code` and `pre` (`HTMLCode`, `HTMLPreformatted`); a block
  quote (`Quote`).
- **A paste from Word** names `<h5>` and `<h6>`, `MsoQuote`, `MsoIntenseQuote` and
  `MsoListParagraph`.

In a document that lacks them, the agent's `#####` answered `style.not_found`, and a paste left the
paragraphs plain.

docx4j (Java) carries Word's definitions of 164 built-ins in `KnownStyles.xml`
(`docx4j-core/src/main/resources/org/docx4j/openpackaging/parts/WordprocessingML/`), and
`PropertyResolver.activateStyle(styleId)` adds one from there, with what it is based on.

**Asked:** that `styles.ensure` fall back to `KnownStyles.xml` for an id its present sources lack,
closing over `w:basedOn` and `w:link` as it does now. One correction to the file: its `Heading5`
and `Heading6` carry a `w:numPr` naming `w:numId` 3, left over from the document they were taken
from. A port should drop it, as the editor's copy does; a spliced heading would otherwise name a
list the document may not have.

**Meanwhile** the editor carries the eleven definitions it needs, copied from `KnownStyles.xml` with
that `w:numPr` dropped. `knownstyles.mts`'s `ensureStylesIn` asks the engine first and splices its
own copy only when the engine throws. The eleven are `Heading5`, `Heading6` and their `Char`
styles, `Quote`, `IntenseQuote` and their `Char` styles, `ListParagraph`, `HTMLCode`,
`HTMLPreformatted` and `HTMLPreformattedChar`. Once a release carries the fallback, the editor's
copy goes.

*Section 70 (2026-12-29) changed what this says of the list styles and TOC Heading: they keep their numbering.*

**Implemented 2026-10-09.** `src/parts/wml/knownStyles.mts` carries docx4j's `KnownStyles.xml`
verbatim (164 styles; docx4j `VERSION_17_3_2`, the file last changed at `752e200eb`), and
`styles.ensure` looks there last, after the defaults, the nine spliceable styles, the comment
styles and `PlaceholderText`, closing over `w:basedOn` and `w:link` as before (`Heading5` brings
`Heading5Char`; `Quote` brings `QuoteChar`). The `w:numPr` the file left on its styles is dropped
as they are read - not only on `Heading5` and `Heading6`: every heading carries one naming
`w:numId` 3 (an outline list of the document the file was taken from), `ListBullet` to
`ListNumber5` name lists 4 to 13, `Subtitle`, `TOCHeading`, `ArticleSection` and two more name
others, and no numbering definition comes with the file - so a known style never names a list
the document lacks, and a list style comes through as the indented paragraph style it is
without its numbering, which a caller gives it through `pkg.numbering`. The document's own
definition wins as before; an id none of the sources carry still throws, the message naming
`KnownStyles.xml` among them. `test/known-styles.test.mjs`: the editor's eleven and a sample of
the rest; `Heading5` spliced with its `Char`, the file's definition less its `w:numPr`, a
paragraph styled with it saved and reloaded; the HTML code styles and `Quote`; a document's own
`Quote` kept; `ListBullet` without its numbering; the unknown id refused. Closes the editor's
UPSTREAM-20 when 0.4.0 is installed.

## 42. A request from the editor after Word check 39: columns added, in Word's three layout modes (2026-10-09)

*Asked by the editor (its ED-005 sections 12.78 and 12.79), after Jason asked whether its column
work belongs in the engine. **Implemented 2026-10-09** at Jason's word, released in 0.4.0: section 42.5.*

The content API has `Table.addRows`, `Table.deleteRows`, `columnWidths()` and a cell's `width`,
but no way to add a column: an agent or a script working through the engine cannot. The editor
has a column command of its own over ProseMirror (`table.addColumns`), with the rules below
in two places (its command and its export), held to Word 365's save by `check39.test.mts`
(`test/fixtures/check39/` here, the same files). What the engine should own is the file
knowledge: what Word writes.

### 42.1 The calls

Office JS's shapes, as the rest of this surface:

- `Table.addColumns(insertLocation: 'Start' | 'End', columnCount: number, values?: string[][])`,
  returning nothing in Office JS (the table's `rows` read back the cells); here the new
  `TableCell`s per row would be a useful extension, as `addRows` returns rows.
- `TableCell.insertColumns(insertLocation: 'Before' | 'After', columnCount: number, values?: string[][])`.
- Lower priority, for symmetry: `Table.deleteColumns(columnIndex: number, columnCount?: number)`
  and `TableCell.deleteColumn()`.

`values` is by row, then by new column, as Office JS takes it. A new cell holds one empty
paragraph, or the value's text, with the cell properties of the cell beside it (its `tcPr` less
`gridSpan` and `vMerge`), so a shaded or bordered column continues as Word's Insert Right does.

### 42.2 What Word writes per layout mode (check 39, Word 365)

Word's three choices as its Table Properties states them, read from the file: `w:tblLayout
fixed` is **fixed**; a `w:tblW` in percent is **AutoFit to window**; anything else is **AutoFit to
contents** (docx4j's reading too, `docx4j-export-fo/docs/word-layout-rules.md` section 6). The
probe is one two-column table of the text width per mode; Insert Right in the first cell wrote:

| Mode | The new column | `w:tblW` | `w:tblGrid` | `w:tcW` |
|---|---|---|---|---|
| Fixed | copies the width beside the caret (4,513 twips) | grows with the grid, 9,026 to 13,539, past the margin | 4513, 4513, 4513 | 4513 dxa each |
| Window | the table keeps 100%, the columns make room | 5000 pct, unchanged | 3005, 3006, 3006 | 1666, 1667, 1667 pct |
| Contents | the table and its cells stay automatic | 0 auto, unchanged | 593, 222, 597 (Word's measurement of the text) | 0 auto each |

What to take from it:

1. **Fixed:** the new column's width is the neighbour's; the grid gains it; a `w:tblW` in twips
   grows by it. Nothing is rescaled, and the table runs into the margin.
2. **Window:** the grid is rescaled to the width it had. The probe's two columns were equal, so
   it cannot tell a proportional rescale from an equal share; the editor keeps the proportional
   one, and a second probe with unequal columns would settle it. The cells' `w:tcW` are their
   share of the table in fiftieths of a percent, the cumulative shares floored (1666, 1667,
   1667, not 1667 three times).
3. **Contents:** `auto` throughout; the grid is Word's cache of its last layout pass, measured
   from the text, which the engine cannot measure and need not: Word and docx4j measure afresh
   at open. The engine writes a grid of the right shape (the neighbour's width copied, the rest
   as they were) and leaves the measurement to the consumer.
4. **The form of a cell's width** follows the cell's own `w:tcW` type, else the table's `w:tblW`
   type, else twips. That is a rule for every writer of a cell width here, `TableCell.width`
   included, which sets `dxa` today whatever the table states.
5. **The text width** for the window case is the section's (`w:pgSz` less the margins and the
   gutter), as `Body.mts` and `InlinePicture.mts` read it; A4 with 2.54 cm margins when there
   is none (9,026 twips, `DEFAULT_WIDTH`).

### 42.3 The tracked form

Section 29's measurement table (the row "Column added, deleted; cells merged"): Word tracks a
column added as the table change (a `w:tblPrChange`, a `w:tblGridChange` recording the old grid,
a `w:tcPrChange` on every cell of every row) plus a `w:ins` on the new cells' text, no
`w:cellIns`; its Reject All left the column, empty. The editor's command is untracked because
its model holds none of that; the engine, which tracks inside `withTracking`, is the one place
Word's tracked form can come from, and the agent's tools (docx4j-ts-editor `packages/editor-mcp`)
would get a tracked column add through it. A column deleted is not tracked by Word (known issues,
entry 2), so `deleteColumns` under tracking either refuses or removes untracked, to be decided
by what Office JS does (to measure).

### 42.4 Holding it, and what the editor does meanwhile

- **Fixtures:** `test/fixtures/check39/` (the probe and Word 365's save, with a README); a test
  runs the three insertions over the probe and compares `w:tblW`, the grid and the first row's
  `w:tcW` against the save, the contents table by shape alone.
- **The editor's side:** once a release carries the calls, `table.addColumns` gains an `api`
  line (`Word.*` form), and its `api.test.mts` and `agreement.test.mts` hold the editor's export
  to the engine's output over the same fixture, the standing pattern for every command with
  an `api` line. The editor's ProseMirror half, its drawing of the three modes and its Table
  properties dialog stay where they are.
- **Not a move:** this is new engine code under this CR, not the editor's table code moved down
  (ED-001 decision 26 covers a module moved whole; the editor's is tangled with ProseMirror).

### 42.5 As implemented (2026-10-09)

`src/model/content/tableColumns.mts` holds the file knowledge, `Table.mts` the calls;
`test/table-columns.test.mjs` holds it to check 39's save and check 40's (42.6). The suite: 800.

1. **The calls**, in Office JS's shapes: `Table.addColumns('Start' | 'End', columnCount, values?)`,
   `TableCell.insertColumns('Before' | 'After', columnCount, values?)`, `Table.deleteColumns(columnIndex,
   columnCount = 1)` and `TableCell.deleteColumn()`; `values` by row, then by new column. The two
   inserts return the new cells per row (an extension, as `addRows` returns rows); a row whose
   spanning cell grew instead has none. `Table.layoutMode` reports the mode (extension), and
   `layoutModeOf`, `gridWidthsOf`, `widthTypeOf`, `textWidthTwips` and the two grid operations
   are exported for a caller working on the tree.
2. **Where the new cells go.** The boundary is a grid column index; each row is read against the
   grid through its cells' `w:gridSpan` and its `w:gridBefore`/`w:gridAfter`. At a cell's start the
   new cells go before it; inside a spanning cell they go before that cell too and its span is
   kept (check 40b1: Word shifts the span right rather than widening it; a first version here
   widened it); strictly inside a row's skipped columns the skip grows, at their edge the cell goes
   in the row; past a row's last cell they go after it. A cell-level content control's content is
   the container when the neighbour is in one. **The template is the column to the right of the
   boundary when there is one, else the left** (check 40: Insert Right in a narrow cell beside a
   wide one took the wide width, 40a1; Insert Right in a spanning cell took the column after it,
   40b2; a first version here took the caret's side), and a new cell takes from that cell its
   **shading** (`w:shd`) and its width's form, and its paragraph's properties - the first
   paragraph's `w:pPr`, the mark's run properties included (centred and bold, right-aligned and
   italic in check 41) - and **not** its borders, vertical alignment, span, merges, markers or
   record (check 41: Word left the thick red border and the bottom alignment behind, from either
   side; what else of a `w:tcPr` Word copies - margins, text direction - is not measured, and
   nothing else is copied here); it holds one empty `w:p` as Word writes one, or the value's text.
3. **The widths, per mode** (42.2): the grid gains the neighbour's width per new column; **fixed**
   adds the same to a `w:tblW` in twips; **window** rescales the grid to the width it had
   **proportionally** (check 40a2: the shares Word wrote, 996/2002/2002, are the engine's to the
   unit; an equal share would have been 1666/1667/1667; floors, the remainder to the largest
   fractions, earlier columns first; Word's own grid, 3005/3006/3006 or 1797/3610/3610 summing to
   9,017, is its layout's measurement and not reproduced) and writes every cell's percentage again
   as the cumulative floored shares; **contents** changes nothing but the grid's shape. A new cell's width is written in the form it takes (42.2
   item 4): the neighbour's `w:tcW` type, else the table's `w:tblW` type, else twips; `auto` stays
   `auto`. A table with no `w:tblGrid` gets one from its first row (stated twips, else equal columns
   over the text width). `TableCell.width` now writes percent on a cell in percent (the points as a
   share of the section's text width) and twips otherwise.
4. **Deletion.** The cells covering only the removed columns go, a spanning cell shrinks, a row's
   skipped columns shrink, the grid loses the columns and a `w:tblW` in twips their width; window
   mode rescales and rewrites the shares; a cell in twips whose span shrank is written from the
   grid. The last columns gone, the table goes. **Tracked, the cells still go, untracked, and the
   table change is recorded** (check 40c: Office JS's `deleteColumns` with tracking on removed the
   cells - no `w:del`, no `w:cellDel` - and wrote a `w:tblPrChange` with the old width, a
   `w:tcPrChange` on every remaining cell and a `w:tblGridChange` holding the grid *as it is
   after*; `getTrackedChanges` listed one `Formatted` change for the table, the remaining cells'
   text). Word's own Delete Columns writes nothing at all (known issues, entry 2); the engine
   follows Office JS, the surface it mirrors. A first version here removed untracked with no
   record.
5. **The tracked form** (42.3), written by the insert while changes are tracked, as Office JS's
   `addColumns` writes it (checks 40c and 41c): a `w:tblPrChange` with the properties as they
   were, a `w:tcPrChange` on **every** cell - those that were there recording their properties,
   even where nothing changed, as check 27 saw, and the new cells recording theirs as made - a
   `w:tblGridChange`, and the new cells' runs in a `w:ins` with **no** mark insertion; no
   `w:cellIns`. The recorded grid is the grid **as it is after the change** where nothing was
   rescaled (fixed; a column removed; Word's record both ways, a first version here recorded the
   old grid); where the columns were rescaled (AutoFit to window) it is the old and new column
   edges together - the grid with the new column at its copied width, and the same rescaled,
   merged - every cell's record spanning the merged columns its unscaled extent covers and a new
   cell's recorded width the placeholder `1 pct`, exactly check 27's form and what Word wrote in
   check 41c. **An AutoFit-to-contents add records nothing** (check 41c: no `w:tblPrChange`, no
   `w:tcPrChange`, no grid record; the text insertions alone), nor does a contents-mode deletion
   here, by the same reading. A record already on the table or a cell (an earlier pending change)
   is kept, so the original state stays the recorded one. `getTrackedChanges` then lists one
   `tableProperties` change for the table (section 35's kind) and the text as insertions, which
   Office JS itself holds back until the table change is accepted (check 27); accepting drops the
   records and keeps the column; rejecting puts the recorded properties and cells back over the
   recorded grid, which `collapseGrid` folds to one column per cell again, and leaves the column,
   empty - Word's Reject All left it the same way (section 29's measurement).
7. **`Body.insertTable` writes Word's default form** (2026-10-09, before the release, from the
   editor's check 42 in Word 365, Insert Table with its defaults: `w:tblW w:w="0" w:type="auto"`,
   no `w:tblLayout`, the cells in twips sharing the text width, `Table Grid` as the style): the
   builder's grid and cells, and the table's width made automatic where it had been the text
   width in twips. No style is set (what Office JS's `insertTable` gives a table is unmeasured;
   `Table.style` sets one). `layoutMode` reads it as AutoFit to contents, as Word's dialog does.
   **Since CR-038 section 7.14** (22 December 2026), measured by its Office JS rounds: `Table Grid`
   and `w:tblLook` `04A0`, Office JS's `insertTable`'s form, the style defined on save.
6. **Held by:** the three insertions over check 39's probe, the fixed table equal to the save in
   `w:tblW`, grid and every `w:tcW`, the window table in `w:tblW` and every `w:tcW` with a grid of
   three summing to 9,026, the contents table in `w:tblW` and every `w:tcW`; adds at the start and
   end and inserts before and after with values, reloaded; a shaded, centred neighbour's
   properties copied and a `vMerge` not, fixed mode growing the table; a spanning cell widened and
   a `w:gridBefore` grown; a table without a grid; deletions in each mode, a span shrunk, the table
   gone with its last columns; the width setter's forms; and the tracked form, listed, accepted
   and rejected.

### 42.6 Word check 40 (2026-10-09): the three open points measured

Asked by Jason ("let's measure"); `test/fixtures/check40/`, five files from its `build.mjs` and a
Script Lab snippet, run the same day in Word 365 (16.0.20430.20118), the saves and the Office JS
JSON beside the originals, each held by a test. What it settled, and what moved in the engine:

| Case | Word 365 | The engine before | Now |
|---|---|---|---|
| 40a1: window table, columns 3,000 and 6,026, Insert Right in the narrow cell | cells 996 / 2002 / 2002 pct, grid 1797 / 3610 / 3610 | 1247 / 1247 / 2506 (the narrow neighbour copied) | the column to the right of the boundary is copied: 996 / 2002 / 2002, the shares to the unit |
| 40a2: the same, Insert Left in the wide cell | the same as 40a1 | 996 / 2002 / 2002 | unchanged: the rescale is proportional, as built (an equal share would be 1666 / 1667 / 1667) |
| 40b1: fixed, row 1 a cell spanning columns 1 and 2; Insert Right in row 2's first cell | a new cell **before** the spanning cell, its span kept at 2; grid 3009 / 3009 / 3009 / 3008; `w:tblW` 12,035 | the span widened to 3 | as Word: the new cell before the spanning cell |
| 40b2: Insert Right in the spanning cell | the new column 3,008 wide (column 3, to the right of the boundary); `w:tblW` 12,034 | 3,009 (column 2) | as Word |
| 40c: Office JS `deleteColumns(1, 1)`, tracking on | the cells gone, no `w:del`; `w:tblPrChange` (old width), `w:tcPrChange` on the remaining cells, `w:tblGridChange` holding the grid as after; listed `Formatted` | removed untracked, no record | as Word |
| 40c: Office JS `addColumns('End', 1, ...)`, tracking on | the last column copied; `w:tblPrChange`, `w:tcPrChange` on every cell, the new ones included, `w:tblGridChange` holding the grid as after, the new text in `w:ins`, no mark insertion; listed `Formatted` only (the insertions held back, check 27) | the old grid recorded, no record on the new cells, the marks inserted | as Word |

**Check 41** (the same day, Jason: "let's measure those 2 things"; `test/fixtures/check41/`) took
the two points that left:

| Case | Word 365 | The engine before | Now |
|---|---|---|---|
| 41a: Insert Right from a yellow, centred, red-bordered, centred-bold column into a blue, bottom-aligned, green-bordered, right-italic one; 41b: Insert Left from the blue side | the same both times: the new cell blue, no border, no vertical alignment, its empty paragraph right-aligned with an italic mark - the right-hand cell's shading and paragraph properties | the right-hand cell's whole `w:tcPr` less span and merges, a plain paragraph | as Word: `w:shd` and the width's form, and the paragraph's `w:pPr` |
| 41c: Office JS `addColumns('End')`, tracking on, AutoFit to contents | no record of any kind; `w:tcW auto` on the new cells; the grid Word's measurement; listed as two `Added` | records holding no difference (not listed, but written) | nothing recorded |
| 41c: the same, AutoFit to window | `w:tblPrChange`, every cell's `w:tcPrChange` with its old share and a `w:gridSpan` of 2 over a seven-column recorded grid (the old edges, the new column appended at its copied width, and the rescaled edges, merged), the new cells recorded as `1 pct`; cells 1250 pct each; listed as one `Formatted` | the grid as after recorded, the new cells' made width | as Word: the merged-edge grid, the spans, the placeholder; the shares to the unit |

Nothing of section 42 is unmeasured now but what a `w:tcPr` holds beyond shading, borders and
alignment (margins, text direction, fit text), left uncopied.

## 43. `Range.hyperlink` and `insertContentControl`: refusals first, the whole slice, and a link over inserted text (2026-10-12)

Reported by the docx4j-python session at Jason's request, from its own port (its CR-003 section 21.3
items 5 to 8, commit `738d536`). Each was reproduced here on 0.4.0's code before the fix:

1. **A refused hyperlink had already changed the document.** The setter unwrapped the links the range
   touched, added the relationship and split the runs, and only then refused a range over no run or
   over runs in more than one holder. Linking "see this" across the edge of a content control holding
   a link on "this" was refused, but left "this" unlinked, an orphan relationship and split runs.
2. **What lay between the runs was dropped, and a run doubled.** Both wrappers replaced as many items
   as there were runs, from the first run on, instead of the slice from the first run to the last. A
   `w:bookmarkStart` between the runs of "be|ta" went, and "ta" stayed outside the wrapper as well as
   in it: "alpha beta gamma" read "alpha betata gamma". `insertContentControl` did the same (found here,
   not in the report).
3. **A link over text in an insertion went into the `w:ins`.** A `w:hyperlink` cannot be there
   (`CT_RunTrackChange` holds `EG_ContentRunContent` only), and the model marshalled it with an
   `xsi:type`. The engine makes this case itself: text typed under tracking, then linked.
4. **A tracked deletion between the runs was not seen.** A `w:del` has no text in the accepted view,
   so the one-holder check passed. Then item 2's slice lost the deletion and doubled a run, against
   the rule that a range spanning a tracked change is refused.

Fixed, in `Range.mts`:

- **Every refusal before anything changes.** `refuseUnlinkable` runs before the unwrap, the
  relationship and the splits. It judges the range as it would stand once the touched links were
  unwrapped (their runs then in the list holding them): a part for an address, a run covered
  (`coveredSegments`, which reads the segments a split would cut as covered), one holder for every
  run, no tracked deletion between them, and a revision that can be split. `insertContentControl`
  makes the same checks before its splits.
- **The whole slice.** `wrappedItems` takes everything from the first run covered to the last, so a
  bookmark, a comment's range or a proofing mark between them goes into the wrapper (`w:hyperlink` and
  `w:sdtContent` both hold `EG_PContent`).
- **A tracked deletion or moved-away text between the runs is refused** (`refuseTrackedDeletion`), by
  both wrappers, as the docx4j-python session refuses it.
- **A link over runs in a `w:ins` or `w:moveTo` goes between the revision's halves**, the runs in it
  inside a revision of the same kind and attributes with a new `w:id`, tracked or not. This is the
  docx4j-python session's form, and the one `insertContentControl` already wrote over inserted text
  (section 37 item 7). Word's own form for a link set on inserted text is a HYPERLINK field inside the
  one `w:ins` (check 30, `link-on-inserted-text`). That form has no `w:hyperlink` for this getter to
  read, so it is not used. Check 30 measured how Word treats this form when it comes in: three changes
  listed, and an empty `w:hyperlink` left on reject. The id comes from `nextAnnotationId`, so no tracker
  is needed. The revision helpers `revisionAround` and `placeInRevision` are shared with
  `insertContentControl`, whose revision branch also now applies only where the run is directly in the
  revision. Before, a run in a hyperlink inside an insertion took a `-1` index there.

Tests: four in `test/content.test.mjs`, after the hyperlink tests. The refusal leaves the body and the
relationships as they were, and the inner link reads its address. The bookmark case and the deletion
case run for both wrappers. The link over inserted text is checked both untracked and typed under
tracking, with a round trip. All four fail on the code before the fix. Released in 0.5.0.

## 44. Accepting and rejecting, two departures from Word: an inserted field, and a note whose reference goes (2026-10-16)

Both were found while answering the docx4j session's questions for its CR-043 (accepting and
rejecting tracked changes in docx4j-core). The second was the docx4j session's finding, from Word's
saves. Both were reproduced on main before the fix, and fixed at Jason's word.

1. **A field Word inserted under tracking.** Word's form (check 30, gestures `field-inserted`, Word
   16.0.20326.20158) is one `w:ins` around the field's begin and instruction runs and another around
   its end run, with the separator and the result run plain between them.
   - Office JS listed one `Added` change, text "1" (the result).
   - Word's Reject All took the whole field away, separator and result included, and left "Kept.".
     Accept All kept the field.
   - The engine listed two `Added` changes with empty text. Rejecting removed only the two insertions
     and left "Kept.1": the separator and the result, with no begin or end.
2. **A footnote whose reference goes with removed content.** In the editor's `review-for-word` file as
   Word 15 saved it, note 1's reference is inside a `w:ins` and note 2's inside a `w:del`.
   - Word's Accept All left only note 1 in `footnotes.xml`, and its Reject All only note 2. Word
     2010's saves agree.
   - Word's save also renumbered the remaining note to 1.
   - The engine removed the reference with its run and left the note in the part, referenced from
     nowhere.

Fixed, in `TrackedChange.mts`:

- **The field is one change** (`kind: 'field'`, `insertedFieldAt`). The form it recognises:
  - a `w:ins` that opens a field and does not close it;
  - then plain runs and markers;
  - then a `w:ins` by the same author in which that field ends.

  The change's text and range are the result's (the instruction is not text), and it groups as an
  insertion.
  - Rejecting removes the insertions and the plain runs between them, last first, so that a comment's
    range is judged once the field's text is gone (section 38 item 1's rule). A bookmark, a comment's
    range or a proofing mark between them stays where it stood.
  - Accepting unwraps the insertions.
  - Anything else is not this form and is listed as before: another revision or author in between, a
    run whose formatting changed, a run holder, or a field that ends in a plain run.
  - A field wholly inside one `w:ins` needed no change, since that `w:ins` already takes it whole.
- **A note goes with its reference.**
  - While a change is accepted or rejected, whatever it removes is searched for `w:footnoteReference`
    and `w:endnoteReference`. That covers a `w:ins` or `w:del` with its runs, a row, a cell, a move's
    other half, and the inserted field. The ids found go into the package's new `pendingNoteRemovals`,
    an extension beside `pendingCommentRemovals`.
  - The entries go from the notes parts when the package is saved, each unless a reference to it still
    stands in the main document. An accepted move whose destination still references a note keeps it.
  - The notes parts are read only when something is pending. Separators are never removed.
  - The remaining notes keep their ids; Word's save renumbers them, and nothing here does.
  - A row or cell change has no paragraph to reach the package through, so it now carries the body
    it is in: `TrackedChange.body`, a new optional third constructor argument, which
    `trackedChangesOfRow` and `cellChangeOf` take.

An endnote is taken the same way. The docx4j session's CR-043 phase 0 probe (Word 16.0.20326,
2026-10-16, its `docx4j-core-tests/src/test/resources/revisions/cr043/`, cases C12 and C12b, committed
there in `5e895232f`) measured it: an endnote whose reference was deleted went on Accept All, and an
inserted one went on Reject All. Run on that probe's file, the engine's acceptAll and rejectAll leave
the same endnotes as Word's saves.

Tests: three in `test/tracking.test.mjs`, after check 30's control tests.

- The field case runs on Word's own markup from `check30/result.json`. The listing equals Office JS's.
  Reject all, and the one change rejected on its own, leave Word's reject-all markup, and accept all
  leaves Word's accept-all markup. A field whose end is plain is listed as before.
- The footnote case runs on the editor's three Word 15 files, copied into
  `test/fixtures/revisions/review/`. After acceptAll or rejectAll and a save, the notes' texts and the
  number of references are Word's.
- A built package:
  - a note with two references, one of them deleted, is kept;
  - a note in an accepted deleted row goes;
  - an endnote whose reference is deleted goes;
  - reject all keeps them all.

All three fail on the code before the fix. Released in 0.5.0.

## 45. Accepting and rejecting: a bookmark goes whole with the content it marked (2026-10-16)

Found by running the engine's acceptAll and rejectAll on the tracked file of docx4j's CR-043 phase 0
probe and comparing the result with Word's saves of the same file. The probe ran in Word 16.0.20326 on
2026-10-16; its files are docx4j's `docx4j-core-tests/src/test/resources/revisions/cr043/`, committed
in `5e895232f` on `VERSION_17_3_3`, which was local in docx4j when this was written. Fixed at Jason's word.

- **C11, a bookmarked word deleted.** Word wrote the bookmark's start before the `w:del` and its end
  inside it. Word's Accept All removed the bookmark, both markers. The engine removed the end with the
  `w:del` and left the start, which is half a bookmark.
- **C11b, a bookmark put on inserted text.** Both markers are outside the `w:ins`. Word's Reject All
  removed the bookmark. The engine left both markers, with nothing between them.
- Each of Word's saves kept the other bookmark over its text.

The rule is docx4j CR-043's (section 3.2): a bookmark with its start or its end inside removed content,
or around content that goes and is left empty by it, is removed whole, and a bookmark that was empty
before stays. Word measured the two cases above. The rest is docx4j's reading, followed here so that the
two ports agree:

- a bookmark that loses a marker goes even when content is left beside it (not measured);
- a bookmark around a deletion that is accepted goes (docx4j's U15, by symmetry with C11b);
- a point bookmark, its start and end together as Word's `_GoBack` is, stays.

Fixed, in `TrackedChange.mts`:

- Section 44's scope for notes (`collectingNotes`) is now `resolving`: one resolution for a change and
  every change resolved inside it. `Body.acceptAll` and `rejectAll` run all their changes in one.
- Before the first removal the bookmarks of the change's part are read. A removal is anything
  `discarding` sees, and also a paragraph join. For each id the reading records which markers stand and
  whether content stands between them. Content is text (deleted and inserted alike), a tab, a break, a
  symbol, a drawing, a field character, a note's reference, and a paragraph's mark, so a bookmark over a
  paragraph boundary is not empty.
- When the resolution ends the bookmarks are read again. A bookmark that was whole before and has lost a
  marker, or had content and has none, loses both markers. One already broken before, or gone whole
  with the content it was in, is left alone.
- The whole part is read, not the body, so a marker in another paragraph or cell is found. A resolution
  that removes nothing reads nothing.
- The cost is two walks of the part, skipping properties, for each resolution that removes something. On
  a 20,000-paragraph document, accepting one deletion on its own took 26 ms; listing the changes took 12 ms.

Tests: two in `test/tracking.test.mjs`, after section 44's.

- Word's case runs on the probe's tracked file and Word's two saves, copied into
  `test/fixtures/revisions/cr043/` (byte for byte as in `5e895232f`). After acceptAll and after
  rejectAll, the engine's bookmarks, and the text each covers, are Word's.
- Built markup holds five bookmarks: one losing its end with text beside it, one around a deletion, a
  point bookmark, one around a deletion and text, and one from a paragraph into an insertion in the
  next. They are checked after accept all, after reject all, and after one deletion accepted on its own.

Both fail with the bookmark pass disabled. Released in 0.5.0.

**Measured, not fixed.** The same comparison found two further departures; they are recorded here, and
nothing is scheduled.

- **Math.** The engine does not see revisions inside `m:oMath`. On docx4j's
  `tracked-changes-equations.docx` (its `docx4j-core-tests/src/test/resources/`) it lists no change and
  leaves 39 revision elements. Word marks an inserted structure such as `m:sSup` by a `w:ins` in its
  `m:ctrlPr`. Word's Reject All removed such a structure whole; its Accept All kept the structure and
  dropped the marker.
- **Stories.** `Body.acceptAll` resolves its own story, the API being shaped on Office JS's `body`.
  Word's Accept All (`Document.AcceptAllRevisions`, as the probe called it) resolved every story. On
  the probe's file the engine leaves the changes in a text box (C22, inside `w:txbxContent`) and in the
  endnotes' text (C21's, and the text of C12b's inserted endnote).

Both fixed on 2026-10-18: the stories in section 49, the math in section 51.

## 46. Accepting and rejecting: the parts only removed content referenced (D7, fixed) and a row indent rejected (C23, recorded) (2026-10-17)

Both came from docx4j's agreement run, its CR-043 section 14, which compared docx4j's, this package's
and docx4j-python's accept and reject with Word's on the CR-043 probe (section 45 describes the probe's
files). This session confirmed both on its own build on 2026-10-16. Jason, 2026-10-17: record both, fix
D7 now and leave C23 for later.

### 46.1 D7: a part only the resolved content referenced (fixed)

**Word's saves.**
- C05 deletes a picture: Word's Accept All took its image part.
- C04 inserts a picture: Word's Reject All took its image part.
- C06 deletes a section break: on Accept All the merged section keeps the following section's header
  and footer references, and the first section's headers and footers went. The tracked file's six
  header parts and six footer parts were three and three in Word's save.

**The engine before.** It removed the content and left its relationships and parts. A save then carried
parts referenced from nowhere: 3 headers, 3 footers and an image after Accept All, an image after Reject
All. The picture someone deleted, and the text of the headers that went, were still inside the file.

**The rule** is docx4j's (its CR-043 section 3.2; D7, decided by Jason 2026-10-16):
- Every relationship the removed content referenced, through any `r:` attribute, is a candidate.
- A candidate goes when nothing left in its part references it.
- The part it targeted goes when no relationship anywhere in the package targets that part, and so does
  whatever that part alone related to.
- Word measured images, headers and footers. The other kinds (charts, OLE objects and their previews,
  `v:imagedata`) are docx4j's reading, not measured.

**Fixed,** in `TrackedChange.mts`:
- Section 45's resolution scope now knows its part: `resolving` takes the change's `Body`, and so its
  part.
- `discarding` records the relationship ids of what it is handed. A paragraph join also hands it the
  `w:pPr` it drops, whose `w:sectPr` references the section's headers and footers.
- The ids are read off the model's mapping, as docx4j reads its fields' `@XmlAttribute`: each type's
  properties whose attribute is in the relationships namespace (`CTBlip`'s `embed` and `link`, a header
  reference's `id`, ...). An `otherAttributes` map is read too, and so is any DOM in the tree.
- When the resolution ends, `dropRelationshipsUnused` walks the part once for the ids still in use, and
  removes the other candidates' relationships. A target with no source relationship left
  (`Part.sourceRelationships`) is removed from the package, and `RelationshipsPart.removeParts` takes
  what it alone related to.
- This happens when the resolution ends, not on save as section 44's notes do. So after `acceptAll` the
  package no longer has the part.

**The cost.** Nothing extra unless removed content referenced a relationship; then one walk of the part.
On a 20,000-paragraph document, accepting one deletion on its own took 72 ms when the deletion held a
picture, against 29 ms for a deleted word (23 ms before this change).

**Tests:** two in `test/tracking.test.mjs`, after section 45's.
- Word's case runs on the probe's tracked file and Word's two saves. After acceptAll and after
  rejectAll, the number of header parts and of footer parts, and the images' bytes, are Word's, and no
  header, footer or image relationship is left unreferenced. After acceptAll the headers' and footers'
  text is Word's too. After rejectAll it isn't, because `Body.rejectAll` resolves only the body's story
  (section 45).
- Built markup holds four pictures: one deleted; one inserted; one deleted beside a kept use of the same
  relationship; and one deleted that a header also shows, through its own relationship to the same image
  part. They are checked after accept all, after reject all, and after a save and reload.

Both fail with the settling step disabled. Released in 0.5.0.

**Not done.** A note section 44 removes takes nothing with it yet: a picture in a removed footnote stays
in the footnotes part's relationships. The same holds for a removed comment's content. docx4j settles
both (its `Removals.flush` repeats until nothing more goes). Neither is measured here. Done in section 50.

**Found, and fixed in section 47:**
- `insertInlinePictureFromBase64` under `TrackAll` marked the new paragraph's mark inserted but not the
  picture's run. Rejecting it removed the mark and joined the picture into the paragraph before, so the
  picture survived the reject.
- `InlinePicture.delete()` under `TrackAll` removed the picture outright, writing no `w:del`, and left
  its image part.

### 46.2 C23: a row's indent, rejected (recorded, for later)

**The case.** In C23, Author A indented the second row of a two-by-two table by 720 twips (the cells
are 2000 each). Word wrote:
- the grid split to fit the indent, into five columns: 720/1280/720/1280/720;
- on the first row, untracked, `w:gridAfter` 1 and `w:wAfter` 720;
- on the second row, `w:gridBefore` 1 and `w:wBefore` 720, with a `w:trPrChange` holding the old
  `w:trPr`;
- also on the second row, a `w:tblPrEx` that only repeats the table's `w:tblPr`, with a
  `w:tblPrExChange` holding the same.

| | Word | the engine |
|---|---|---|
| Reject All: grid | 2000/2000 | 2000/2000/720 |
| Reject All: first row | no `w:trPr` | `w:gridAfter` 1, `w:wAfter` 720 |
| Reject All: second row | no `w:trPr`, no `w:tblPrEx` | `w:gridAfter` 1, the `w:tblPrEx` kept |
| Accept All: grid and rows | as tracked, the records dropped | the same |
| Accept All: second row's `w:tblPrEx` | gone | kept |

So Word rebuilt the table as it was before the indent. The engine restored the tracked properties and
collapsed the grid (section 35), but kept a 720-twip column that no cell reaches, at the end of both
rows. Either way, Word dropped a `w:tblPrEx` left saying only what `w:tblPr` says. How Word lays out the
engine's leftover column isn't measured.

**docx4j's rule** (CR-043 section 3.2, the table records' row), to follow when this is scheduled:
- collapse the merged grid: grid columns no row keeps apart become one;
- the columns past every row's last cell go, with the rows' `w:gridAfter` and `w:wAfter`;
- the spans are recounted, which takes C23's five columns back to two;
- on accept and on reject alike, a row's `w:tblPrEx` left saying only what the table's `w:tblPr` says
  goes.

The place for it is `tableRevisions.mts`'s grid collapse. Its test would be the probe's table against
Word's two saves.

## 47. Pictures under tracking: inserted and deleted as Word marks them (2026-10-17)

Section 46 found both defects while building its tests. Fixed at Jason's word.

**Word's form**, from docx4j's CR-043 probe (Word 16.0.20326):
- C04, a picture inserted at the end of a paragraph: `<w:ins><w:r><w:drawing>...</w:drawing></w:r></w:ins>`.
- C05, a picture deleted: `<w:del><w:r><w:drawing>...</w:drawing></w:r></w:del>`, the text around it untouched.

**Fixed:**
- **Inserting.** `Body.insertInlinePictureFromBase64` and `Paragraph.insertInlinePictureFromBase64` put
  the picture's run in a `w:ins` while the package tracks changes, as `insertBreak` already does. The new
  paragraph's mark is an insertion as before.
  - `'Replace'` deletes the paragraph's text as `insertText('Replace')` does, a `w:del` under tracking.
    Without tracking it still clears the paragraph's content.
  - Rejecting the insertion takes the picture and, through section 46, its image part.
- **Deleting.** `InlinePicture.delete()` under tracking puts the picture's run in a `w:del`.
  - When the run held more than the picture (text before or after it), the picture first gets a run of
    its own with a copy of the run's properties, so the deletion holds it alone and the text stays.
  - A picture inside a `w:del` or `w:moveFrom` is refused, as editing deleted text is (`assertEditable`).
  - A picture inside its author's own `w:ins` is taken back, as `Paragraph.delete` takes back the
    author's own text, and an emptied `w:ins` goes with it. One inside another author's insertion gets
    a `w:del` within it.
  - Accepting the deletion takes the picture and its image part (section 46); rejecting keeps both.
- **The image of a picture removed outright.** This covers a picture deleted with tracking off and a
  picture taken back.
  - Its relationship ids are queued on the package's new `pendingRelationshipRemovals`, by the part's
    name, so a clone carries them.
  - On save, each goes if nothing in the part references it then, and its image part with it when
    nothing else targets that part.
  - The wait is deliberate: a picture cut and pasted back before the save (the same drawing, so the
    same relationship) keeps its image.
  - The helpers this shares with section 46 moved into `relationships.mts`.

**Tests:** three in `test/tracking.test.mjs`, after section 46's.
- Inserted under tracking: Word's C04 form, at a body's end and a paragraph's. Rejecting takes both
  pictures and their images, and accepting keeps them. `'Replace'` deletes the old text.
- Deleted under tracking: Word's C05 form. The image stays while the deletion references it. A second
  delete is refused. Accepting takes the image; rejecting leaves no `w:del`.
  - A picture between two pieces of formatted text in one run gets a run of its own, both runs
    keeping `w:b`.
  - The author's own inserted picture, deleted, leaves no revision, and its image goes on save.
- Removed outright: the image goes on save, but not the image of a drawing pasted back before it.

Before the fix, the first two fail on the markup, and the third keeps both images. Suite 833 passed. Not
released.

**Found, not fixed.** A picture has no position in the text model, because `segmentsOf` gives a
`w:drawing` no text. So a deletion that works on text passes over pictures:
- Under tracking, `Paragraph.delete()` of "a", a picture, "b" marks the text and the mark deleted but
  not the picture. After Accept All the picture stands in the next paragraph.
- `Range.delete()` over the whole text leaves the picture in the paragraph.

Office JS counts an inline picture in a range; what Word's own `Range.Delete` does with one isn't
measured here. A fix belongs to the text model, with `InlinePicture` as the run-level primitive, and is
not scheduled. Fixed in section 48.

## 48. A picture has a place in the text model: a deletion takes the pictures in its span (2026-10-18)

Section 47 found this; Jason decided on 2026-10-18 to fix it before the next release, with sections 49 to
51 (the gaps sections 45 and 46 recorded).

**Before.** `segmentsOf` gave a picture no segment, so every deletion that works on text passed over it:
- Under tracking, `Paragraph.delete()` of "a", a picture, "b" put the text in a `w:del` and marked the
  mark deleted, and left the picture's run out. Accepting joined the picture into the next paragraph. A
  paragraph holding only a picture had no text to delete, so only its mark was marked.
- `Range.delete()`, `Range.insertText(…, 'Replace')` and `Paragraph.insertText(…, 'Replace')` over the
  whole text left the picture, with tracking on or off. So did a deleted row's cells (`markDeletedInPlace`).

**The model.**
- `segmentsOf(container, { objects: true })` lists each drawn object as a segment with no text, where
  it stands: a `w:drawing` (a picture, a chart, a text box), a `w:pict` or a `w:object` (`OBJECT_ITEMS`).
  Without the option the segments are as before, so `text`, search and every offset are unchanged.
- An object stands between two characters, so one at a span's start or end offset may be in the span
  or outside it, and offsets cannot say which. `SpanEdges` decides:
  - a paragraph's whole range holds the objects at both its edges (`Paragraph.getRange('Whole')` and
    `'Content'`, which now set `Range.whole`);
  - any other range, a search hit among them, holds only the objects strictly inside it.
- So replacing a search hit never takes the picture beside it, and deleting or replacing a paragraph's
  whole content takes every picture in it. A search hit can still run across a picture, since the
  picture has no text; replacing such a hit takes the picture.
- Office JS counts an inline picture as in a range. What Word's own `Range.Delete` does with a picture
  at a range's edge is not measured; the edge rule is this package's.

**Fixed,** in `Paragraph.mts` and `Range.mts`:
- `splice` takes the edges. Under tracking, `deleteText` and `isolate` take the objects in the span with
  its text:
  - an object's run goes into the `w:del`, one `w:del` for consecutive runs;
  - where its run held more, the object first gets a run of its own, as `InlinePicture.delete` gives it
    one (section 47);
  - its author's own inserted picture is taken back.
- With tracking off, the objects in the span are removed with its text.
- The whole-paragraph operations pass `WHOLE`:
  - `delete()`, which now deletes even when the paragraph has no text;
  - `markDeletedInPlace`;
  - the `text` setter under tracking;
  - `insertText('Replace')`;
  - `insertInlinePictureFromBase64('Replace')` under tracking.
- `Range.delete()`, `insertText('Replace')` and the `text` setter pass the range's edges.
- Content removed outright now queues the relationships it referenced, as section 47's picture deleted
  outright does: on save each goes if nothing then references it, and its part with it when nothing else
  targets that part. That covers:
  - `Paragraph.delete()` and the `text` setter with tracking off;
  - `insertInlinePictureFromBase64('Replace')` with tracking off;
  - `Body.clear()`;
  - the objects `splice` removes;
  - an author's own insertion that `deleteText` takes back.

**Tests:** two in `test/tracking.test.mjs`, after section 47's.
- A paragraph deleted under tracking: one `w:del` holding "a", the picture's run and "b". Accepting
  leaves no picture and no image; rejecting brings both back. The same for a paragraph holding only a
  picture, an author's own inserted picture (taken back, its image gone on save), and a deleted row's
  cell.
- Ranges, with tracking on and off:
  - a paragraph's whole range deleted takes the picture wherever it stands (before, between and after
    the text, and alone), and its image goes on save;
  - `insertText('Replace')` deletes the picture with the text;
  - search hits beside the picture leave it, and a hit across it takes it;
  - content removed outright gives up its image on save: `Paragraph.delete()`, `Body.clear()` and the
    `text` setter.

Both fail on the code before the fix. Released in 0.5.0.

## 49. Accepting and rejecting every story (2026-10-18)

Section 45 measured this ("Stories").

**The API.** Office JS resolves changes through `body.getTrackedChanges()`, which covers the body's
story. docx4j (its CR-043, `TrackedChanges.acceptAll(pkg)`) and docx4j-python (its CR-010 section 3.3,
`revisions.accept_all(pkg)`) keep a story's verbs and add one over every story. This package does the
same:
- `Body.acceptAll` and `rejectAll` stay their story's, as Office JS's body is. A text box is a story of
  its own, as Word counts stories, and its host's `Body` does not resolve it. That departs from
  docx4j-python, whose `Body.accept_all` covers the text boxes in its story.
- `WordprocessingMLPackage.acceptAllRevisions()` and `rejectAllRevisions()` are new, asynchronous, and
  named after Word's `Document.AcceptAllRevisions` and `RejectAllRevisions`, which the probe called.
  - They resolve, in docx4j's order, the main document, each footnote, each endnote and each comment
    (each a `Body` over its content), then the headers and footers.
  - In each story they resolve the text boxes too: a `w:txbxContent` in a DrawingML or a VML shape is a
    story of its own (`resolveStory` in `Body.mts`).
  - They return how many changes were listed.
- A story part whose source holds no revision markup (by local name, in any prefix) is not read, so it
  keeps its bytes. A part already unmarshalled is always resolved.
- Each story resolves in a resolution of its own (section 45's `resolving`), so its bookmarks are read
  in its part and its relationships settled there (section 46).

**Measured against Word.**
- On the probe (section 45's files), after either verb and a save, no revision element is left in any
  story, as in Word's saves. Every story's paragraph text is Word's: the main document, the text box
  (C22), the endnotes (C12b, C21), the comments, and the headers and footers.
- The same comparison on check 18's file and on the editor's review file: every story's text is Word's,
  but for one paragraph of the review file. It ends in an inserted space that Word's Accept All save does
  not have. `Body.acceptAll` before this change keeps the same space; not investigated.
- How Office JS lists a text box's changes is not measured.

**Over 474 files** (this package's fixtures and every `.docx` in docx4j-core-tests' resources), 192
hold revision markup. Of their 384 runs (each verb on each file), 338 leave none. 44 leave one range
start of a broken move, a `w:moveToRangeStart` (32 runs) or a `w:moveFromRangeStart` (12). These are
check 20's moves without range markers (cases 12 to 14, and their copies in both repositories), and
`Body.acceptAll` and `rejectAll` before this change leave the same markers; not investigated. 2 are the
Strict sample, which the model does not read.

**Tests:** one in `test/tracking.test.mjs`, after section 48's. On the probe it checks:
- after each verb, no revision left in any story, and every story's text Word's;
- the comments part, which holds no revision, not read;
- `Body.acceptAll` leaving the text box's two revisions and those of the endnotes, a header and a footer.

It fails on the code before (no such verb). Released in 0.5.0.

## 50. What a removed note or comment held goes with it (2026-10-18)

Section 46 recorded this ("Not done").

**Fixed:**
- **Notes.** Section 44's `flushPendingNoteRemovals` now records what each note it removes held:
  - the relationships its content referenced (a picture's image), queued on `pendingRelationshipRemovals`
    for the notes part;
  - the comments whose `w:commentReference` was in it, queued on `pendingCommentRemovals`, their anchor
    being gone.
- **Comments.** A comment removed (`Comment.delete()`, and section 38's pending removals) queues the
  relationships its content referenced, for the comments part.
- **The save** settles comments and notes until nothing more is pending (at most ten rounds), then the
  relationships, as docx4j's `Removals.flush` repeats. A relationship goes when nothing left in its part
  references it, and its part with it when nothing else targets that part.
- Word measured only that a note goes with its reference (section 44) and that a comment goes with its
  text (check 32). The rest is docx4j's reading (its CR-043 `Removals`), followed so that the two ports
  agree; it is not measured.

**Tests:** one in `test/tracking.test.mjs`, after section 49's.
- A footnote whose reference is deleted holds a picture and a comment's anchor. Accepted, the note, its
  image and the comment all go; rejected, all stay.
- A comment holding a picture is deleted, and another one's text goes with a rejected insertion
  (check 32's rule). Each one's image goes on save.

It fails on the code before the fix, first on the note's image. Released in 0.5.0.

## 51. Revisions inside equations (2026-10-18)

Section 45 measured this ("Math").

**Word's forms**, from docx4j's `tracked-changes-equations.docx` (its issue 348, `992c8d572`) and Word's
Accept All and Reject All saves of it (docx4j's CR-043 probe, `5e895232f`; Word 16.0.20326,
2026-10-16), all three now in `test/fixtures/revisions/cr043/`:
- An equation's text inserted or deleted is a `w:ins` or `w:del` inside an `m:r`, around its `m:rPr`,
  `w:rPr` and `m:t` (`CT_MathRunTrackChange`).
- A structure inserted or deleted (an `m:sSup`, an `m:acc`) is a `w:ins` or `w:del` in its `m:ctrlPr`,
  holding run properties.
- Word's Accept All kept an inserted structure, its `m:ctrlPr` holding the recorded `w:rPr`, and took a
  deleted one away whole; Reject All did the reverse. The text revisions resolved as a run's do.

**Fixed,** in `TrackedChange.mts`, after docx4j's `Lister.math` and `Resolver.mathRun` and
`mathStructure`:
- **Listing.** There are two new targets, `mathRun` and `mathStructure`.
  - They are listed from a paragraph's `m:oMath` and `m:oMathPara` in document order, a structure's
    marker before its arguments, and they group as insertions and deletions do.
  - A math run with text and no revision keeps the pieces either side of it apart, as plain text does.
  - A `w:ins` or `w:del` holding math, which the schema allows, is listed as a run's revision (docx4j's
    U7; in no fixture).
- **`mathRun`.** Kept, its content takes its place in the `m:r`. Otherwise it goes, and the `m:r` with
  it when no text is left. Its text is its `m:t`'s.
- **`mathStructure`.** Kept, the marker goes, and the run properties it recorded become the
  `m:ctrlPr`'s `w:rPr` when it has none. Otherwise the structure, two up from the `m:ctrlPr`, goes whole.
  An argument's own `m:ctrlPr` (an `m:e`'s) marks no structure, and its marker goes either way (docx4j's
  U16; not measured).
- **The range.** A math change's range is collapsed where its equation stands, since an equation's text
  is not in the paragraph's text.

**Measured.** The file lists 12 changes, the count docx4j's CR-043 lists and gives as Word's. After
Accept All and after Reject All, all at once or one change at a time, each equation's structures and text
are Word's, every `m:ctrlPr` is Word's, and no revision element is left. Over section 49's 474 files,
`Body.acceptAll` and `rejectAll` save every entry as before, byte for byte, except this file's
`word/document.xml` (948 runs, every saved entry hashed).

**Tests:** one in `test/tracking.test.mjs`, after section 50's: the listing, both resolutions against
Word's saves (all at once and one at a time), and the collapsed range and an argument's own marker on
handwritten markup. It fails on the code before (it lists no change). Suite 843 passed; typecheck passed.
Released in 0.5.0. Section 62.3 (2026-10-23, check 57): an `m:oMath` a resolution leaves empty goes, and its
`m:oMathPara` with it (F1), and a tracked deletion writes this form for an equation it takes whole (D2).

## 52. An SVG picture's image (2026-10-18)

Found by `test/README.md`'s check 43 (CR-010 section 13.4). Jason asked for the fix the same day ("on
second thoughts, do the svg fix now").

**The markup.** Office 2016 and later write an SVG picture as a `pic:pic` whose `a:blip` embeds a PNG
of it, with an `a:extLst` holding an `asvg:svgBlip` (extension `{96DAC541-7B7A-43D3-8B79-37D633B846F1}`)
that embeds the SVG. `loadAndSave.docx`'s icon is one: `rId8` is `media/image1.png`, `rId9`
`media/image2.svg`.

**Office JS.** On a copy of that file (Word 16.0.20326.20232), `getBase64ImageSrc()` gave 1016
characters. That is the length of the SVG's base64, where the PNG's is 5652. Only the lengths were
compared. `getBase64()` gave the PNG.

**Fixed,** in `InlinePicture.mts`:
- `getBase64()` and `getBase64ImageSrc()` give the SVG where the picture has one, and the `a:blip`'s
  image otherwise.
- `svgRelId` and `svgImagePart()` are new extensions beside `relId` and `imagePart()`, which stay the
  `a:blip`'s.
- `imageFormat` reads the same part as `getBase64`: `Svg` for an SVG picture, else the `a:blip`'s
  format. It gave `Png` here before (see check 45 below for the departure).

**Check 44** (Jason, 2026-10-18: "find out what Office JS reports for an SVG picture"; Word
16.0.20326.20232, PC):
- `getBase64ImageSrc()` is the SVG's base64 character for character, which confirms the fix.
- `imageFormat` came back `null`, with no error. One picture cannot say whether that is the SVG picture's
  value or every picture's in this build, so check 45 asked.

**Check 45** (the same day and build): on a copy of the file with a plain PNG (the icon's own PNG, no
`svgBlip`) and a plain GIF added, Office JS gave `null` for the icon, `Png` and `Gif` for the other two.
So **`null` is Office JS's `imageFormat` for an SVG picture**. `@types/office-js` declares the property
non-null, and `Word.ImageFormat` has an `Svg` that Word did not give.

**A departure, decided by Jason the same day** ("that seems like a bug, i would prefer we return Svg and
document this as a departure"): `InlinePicture.imageFormat` gives `Svg` for an SVG picture.
- It agrees with `getBase64`, which gives the SVG's bytes.
- It agrees with what a picture whose `a:blip` points straight at an SVG part already gave (CR-005
  section 9 item 6's binding case). `picture-binding.test.mjs`'s check 38 test asserted `Png` for Word
  365's own save of that picture (its `svgBlip` form), and now asserts `Svg` and the engine's SVG.
- It keeps the declared type non-null, as Office JS's typings have it.
- A script that branches on the format sees `Svg` here where Word gives `null`.
- A deletion already released both relationships (`relationshipIdsIn` reads every `r:` attribute,
  `svgBlip`'s included).

**Found on the way, and fixed below ("The binding"):**
- **The picture binding's `keep` mode** (CR-005 section 9) pointed the `a:blip`'s `r:embed` at the new
  image and left the rest of the `a:blip` as it was, so an `svgBlip` stayed on the old SVG.
  - docx4j's `bind.xslt` (`picture3` and `picture3richtext`, `VERSION_17_3_4`) differs: it writes a new
    `<a:blip r:embed="..."/>` with no children. That drops the `a:extLst`, and the `svgBlip` with it.
  - So the port departed from docx4j here, and docx4j's form shows the new image.
- **`updateFromContentControls`** wrote the `a:blip`'s image to the node, which is an SVG picture's PNG.

**Check 46** (Jason, 2026-10-18, Word 16.0.20326.20232, PC; `fixtures/check46/`). The file holds the icon
three times: unbound (46a), in an `od:Handler=picture` control bound by this package to a red PNG (46b),
and in a picture content control with a `w:dataBinding` to the same node, also bound by this package
(46c). Word's save is beside the original as `46-svg-binding-word365.docx`.
- **46b: for Word the picture is the old icon.**
  - Jason's screenshot shows the black circle with the tick, not the red square the binding put in the
    `a:blip`. Office JS gave the icon's SVG (1016 characters) and `imageFormat` `null`.
  - Saving, Word dropped the red PNG altogether. 46b's `a:blip` is on the same 2414-byte PNG as 46a's,
    which is neither the icon's own PNG (4238 bytes) nor the red one, and appears to be one Word made
    from the SVG.
  - So a stale `svgBlip` is not only what Word shows. A save in Word also loses the bound image.
  - A tag-bound control, which Word does not bind itself, keeps the template's picture.
- **46c: Word rebinds a picture control on open.** Office JS gave a 464-character PNG, the red PNG's
  length, with `imageFormat` `Png`. Word refilled the control from its node when it opened the file and
  holds a plain PNG picture, the SVG gone. So in Word a `w:dataBinding` picture control repairs itself.
  Every other reader of this package's output, and this package's own `getBase64` and `imageFormat`,
  read the stale SVG.
- **Word's own binding writes a bare `a:blip`.** 46c's saved `a:blip` is `<a:blip r:embed="rId10"/>` on
  the red PNG, its `a:extLst` and `svgBlip` gone: the form docx4j's `picture3` writes. Whether Word also
  drops an `a:blip`'s effects (`a:alphaModFix`, `a:lum`, ...) when it rebinds is not measured, since the
  icon has none.

**docx4j and an SVG value** (its session, 2026-10-18, measured on `VERSION_17_3_4`, Linux, no ImageMagick):
`BinaryPartAbstractImage.createImagePart` cannot make an SVG image part.
- Given the bytes alone, xmlgraphics cannot read SVG (docx4j-core has no Batik), and the fallback through
  ImageMagick or GraphicsMagick throws `ImageConverterMissingException` with neither installed. With one
  installed it would rasterise the SVG to a PNG part (not run).
- Given the content type `image/svg+xml`, the content type manager makes a `DefaultXmlPart` (the type is
  XML), and the cast to `BinaryPartAbstractImage` throws `ClassCastException`.
- So a `picture3` binding whose value is an SVG cannot give an SVG picture in docx4j today. It reaches the
  same part creation through `xpathInjectImageRelId` (read in the code, not run). Either SVG form would
  need SVG image parts in docx4j first, a docx4j CR of its own. docx4j's session will put checks 46 and
  47 to Jason when that comes up. This package's `addImagePart` already takes an SVG (CR-005 section 9
  item 6).
- **Corrected the same day** (docx4j's session, after Jason pointed to it): docx4j can add an SVG picture
  by hand. Its `ImageAddSVG` sample (`docx4j-samples-docx4j`, 2021) puts the SVG in a `DefaultXmlPart` of
  type `image/svg+xml` on an image relationship, and writes an `a:blip` holding only the `svgBlip`, with
  no `r:embed`. That is the form this package's binding writes for an SVG value (below), and the one
  Word 365 draws (check 47). What docx4j lacks is SVG in `createImagePart` and `createImageInline` and
  in its readers.
- **docx4j issues**, raised at Jason's request ("ask it to raise 2 github issues"):
  - [plutext/docx4j#699](https://github.com/plutext/docx4j/issues/699): SVG pictures. The image API and
    docx4j's readers don't support SVG.
  - [plutext/docx4j#700](https://github.com/plutext/docx4j/issues/700): binding a picture content control.
    The picture's effects are lost, and an SVG value can't be bound.

**Check 47** (Jason, 2026-10-18; Word 365 16.0.20326.20232, Word 2010, Word 2013; `fixtures/check47/`,
Word's saves beside the originals). Two picture content controls with a `w:dataBinding` this package did
not apply, each showing a green square, were left for Word to bind. A second file held the icon in Word's
form and in an `a:blip` with only the `svgBlip`.
- **Word binding an SVG value (47a)** showed the blue circle. It saved Office's own form: the `a:blip` on
  a PNG it made, and the `svgBlip` on the node's SVG, byte for byte.
- **Word binding a PNG into an `a:blip` with an effect (47c)** showed a pink square. It saved
  `<a:blip r:embed="..."><a:alphaModFix amt="30000"/></a:blip>`, so **Word keeps a picture's effects when
  it rebinds**. docx4j's bare `a:blip` does not.
- **The `svgBlip` alone, no `r:embed` (47b, Jason's suggestion).**
  - Word 365 drew it. Saving, it added an `r:embed` on a PNG it made, as it did in check 38 for an `a:blip`
    on an SVG part.
  - Word 2010 and 2013 drew a red cross, as check 38 found for an `a:blip` on an SVG part, and kept the
    `a:blip` as it was.
  - No Word reported a problem on opening.
- **So Word's binding rule, as measured** (checks 46 and 47):
  - the `a:blip`'s `r:embed` takes the new image, and its effects stay;
  - a raster value takes the `svgBlip` away (46c);
  - an SVG value goes under the `svgBlip`, with a PNG Word makes in the `r:embed` (47a).
  This package cannot make the PNG. For an SVG value, the `svgBlip` alone draws in every Word tried
  exactly as an `a:blip` on the SVG part does (Word 365 draws both; Word 2010 and 2013 a red cross for
  both). It also keeps the SVG where Office puts it. Jason, the same day: "here now in 2026 i don't think
  we need to be too concerned about the behaviour of word 2010 and 2013".

**The binding, fixed** (Jason, 2026-10-18: "implement"), in `InlinePicture.mts` and
`customxml/pictures.mts`:
- **`setBlipImage(blip, relId, svg)`** changes the bound picture's `a:blip` by Word's rule, keeping its
  effects and other extensions. `bindPicture`'s `keep` mode uses it, for Word's picture controls and
  for `od:Handler=picture` without `width`.
  - A raster value goes in `r:embed`, and the `svgBlip` is taken away (with the `a:extLst` when that
    leaves it empty).
  - An SVG value goes under the `svgBlip`, which is added if there is none, and `r:embed` is taken away.
    Before, it went in `r:embed` (CR-005 section 9 item 6).
  - `r:link` is left as it was.
  - The new `svgBlip` is written with the facade's prefix for its namespace, `a16svg`, where Word writes
    `asvg`.
- **`updateFromContentControls`** writes the image `getBase64` gives: the SVG where the picture has an
  `svgBlip`, else the `r:embed`'s image. What Word writes back for an SVG picture is not measured (47a's
  node was left as it was, but nothing was edited).
- **Against Word's saves** (`picture-binding.test.mjs`):
  - Applying `47-bindings.docx`'s bindings gives 47c's blip as Word saved it: the red PNG with
    `a:alphaModFix amt="30000"`.
  - It gives 47a's SVG under the `svgBlip`, byte for byte, as Word's save has it, without Word's PNG.
  - Re-applying `46-svg-binding.docx`'s (both bound pictures' `svgBlip` stale) gives the bare `a:blip`
    on the red PNG that Word saved for 46c.
- **Writing back:** the SVG for Word's own form (47a's save) and for this package's.
- **The CR-005 section 9 SVG test** now asserts the `svgBlip` form.

Against the binding before the fix, those three tests fail.

**Tests:** one in `test/content-c.test.mjs`: the icon's two ids and parts, `getBase64` equal to the SVG's
base64, `imageFormat` `Svg`, and a picture with no SVG unchanged. It fails on the code before (`73933fc`).
Two assertions move to `Svg`: `kept-branches.test.mjs`'s icon and `picture-binding.test.mjs`'s check 38
save. The binding's tests are listed above. Suite 869 passed; typecheck passed. Released in 0.5.0.


## 53. A view whose change is already resolved does nothing (2026-10-20)

CR-011's D4 asked whether a `TrackedChange` view should notice that it is out of date, as docx4j's do
(its CR-043 section 3.1). Measuring the views that aren't checked here found a defect in what is
released.

**The defect.** Nothing stops a view acting after its change has been resolved, whether by the view
itself or by another verb, `acceptAll` or `rejectAll` included. For most kinds a second call then acts
on whatever stands where the change was:

- Accepting a deleted paragraph mark twice joins one paragraph too many: `A`, `B`, `C`, `D` becomes
  `AB`, `C`, `D`, then `ABC`, `D`. The same happens when the view was listed before `acceptAll`.
- After `acceptAllRevisions`, rejecting the formatting changes listed before it restores the
  properties they recorded: a paragraph centred under tracking goes back to left, and bold to not
  bold.
- An inserted row, accepted and then rejected through the same view, is deleted.

**Measured** (2026-10-20) on the main body of the 53 fixtures that hold a listed change. Each listed
change was resolved one way and its view then called again both ways (four orders), and the views
listed before `Body.acceptAll` and `rejectAll` were called after them. A call "changes the document"
when the main document part's tree differs after it:

| Kind (`target.kind`) | The stale call that changes the document | What it does |
|---|---|---|
| `mark`, deleted | accept after accept (29 of 30) or after reject (30 of 30) | joins the paragraph with the next one |
| | reject after accept (1 of 30) | drops the deletion of the mark now standing, the next paragraph's |
| `mark`, inserted | reject after accept or reject (39 of 39) | joins the paragraph with the next one |
| `runProperties`, `paragraphProperties`, `sectionProperties` | reject after accept (80 of 80, 160 of 161, 26 of 26) | restores the properties recorded when it was listed |
| `markProperties` | reject after accept, in its one group with `runProperties` (1 of 1) | the same, by the code |
| `row` | inserted: reject after accept; deleted: accept after reject (26 of 26 each) | removes the row |
| `holder` | reject after accept (1 of 1) | takes the content control away |
| `field` | reject after accept (2 of 2) | removes the field |
| `mathStructure` | inserted: reject after accept; deleted: accept after reject (each of the 9 groups holding one) | removes the structure |
| `group` | as its pieces | |

Unchanged in every order: `run` (`ins`, `del`, `moveFrom`, `moveTo`) and `mathRun`, whose resolution
does nothing once the element has left its list, and `tableProperties`, which reads the table's
records as they stand. No fixture lists a `cell` in its main body. By the code, a `cell` behaves as a `row`
(`removeCell`). What Word does with an Office JS `TrackedChange` whose change is gone has not been
measured.

**The rule** (Jason, 2026-10-20, CR-011 D4: "D4 recommendation accepted"). A view acts only while the
record it was listed for, its `target.value`, is still where it was listed:

| Kind | The record must still be |
|---|---|
| `run` | the element, in its list (as today) |
| `mark` | the paragraph's `w:pPr/w:rPr/w:ins` or `w:del`, the paragraph in its container |
| `runProperties` | the run's `w:rPrChange` |
| `paragraphProperties` | the paragraph's `w:pPrChange` |
| `markProperties` | the paragraph's `w:pPr/w:rPr/w:rPrChange` |
| `sectionProperties` | the section's `w:sectPrChange` |
| `row` | the row's `w:trPr/w:ins` or `w:del`, the row in its list |
| `cell` | the cell's `w:cellIns` or `w:cellDel`, the cell in its row |
| `holder` | the outer pair of markers, in their list |
| `field` | the first `w:ins` of its span, in its list |
| `mathRun` | the `w:ins` or `w:del` in its run (as today) |
| `mathStructure` | the `w:ins` or `w:del` in its `m:ctrlPr` |
| `tableProperties` | (as today: the table's records as they stand) |
| `group` | each piece, by its own kind |

The record is compared by identity, so a record in its place that a later change wrote is not
mistaken for it. Otherwise `accept()` and `reject()` do nothing and return, as a `run`'s already does.

**Not docx4j's counter.** docx4j stamps each view with a count of the accepts and rejects on its
package, and a view listed before the last one throws `IllegalStateException` ("list again"). It is
not ported, and this is a departure:
- **Resolving several views from one listing works today and is used.** `Body.acceptAll` and
  `rejectAll` resolve one listing last first (`Body.mts`), and so does the editor's
  `resolvePreservedOnTree` (its `preserved.mts`). Under docx4j's rule the second view would throw.
  CR-011's section 9 records the editor as listing again after every resolution; this loop doesn't.
- **Doing nothing, not throwing.** A correct loop meets views whose record is gone: accepting either
  half of a move resolves the other half (section 29), and a group's pieces resolve with it.
- **No state on the package.** The check is the view's own, and it also sees a record taken away by an
  edit, which docx4j's count, of its own verbs, does not.

**The resolve-all verbs** go through the same views, so the rule applies to them. Where a join has
given a paragraph the next one's properties (the mark that survives is the next one's, `joinWithNext`),
a view of the first paragraph's `w:pPrChange` listed before the join no longer finds its record and
does nothing, where today it acts on the next paragraph's. Whether that moves any result is for the
tests that hold the all-verbs to Word's saves (checks 18, 20, 22 and 29, the CR-043 probe, the review
file), and for section 49's run over 474 files, compared before and after.

**Tests** in `test/tracking.test.mjs`, each failing on the code before:
- for each kind in the first table, on a fixture that lists it (check 20's `01-type-inside-a.docx`,
  check 22's deleted mark, the CR-043 probe, `tracked-changes-equations.docx`, check 34's control): a
  view resolved one way, then called both ways, leaves the document as its first call did;
- a `cell`, on a table built in the test;
- the views listed before `acceptAll` and before `rejectAll`, each called both ways after it, change
  nothing;
- a loop resolving one listing last first, as the editor's does, still resolves every change.

**Implemented 2026-10-20**, the day it was decided (Jason: "yes").
- `TrackedChange.isCurrent()` holds the second table's checks, and `accept()` and `reject()` return
  before resolving when it fails. `run`, `mathRun`, `tableProperties` and `group` pass, since they
  already do nothing or their pieces decide.
- The first measurement, run again: no stale call changes the document, in any order, nor after
  either "all" verb.
- **The resolve-all verbs are unchanged.** `acceptAllRevisions` and `rejectAllRevisions` were run on 488
  files: this package's fixtures and every `.docx` in docx4j-core-tests' resources. Every part's tree after each verb is identical before and after the change,
  as is the count each returns. The Strict sample, which the model doesn't read, fails both times.
- **Tests:** the one above, which fails on the code before (on check 20's first run formatting
  change: reject after accept). Suite 876 passed; typecheck passed.

**Whether a call acted** (2026-10-20). The editor asked for a boolean: its `resolvePreservedOnTree`
returns how many views it picked, which would overstate once a record can go between the listing and
the call. Jason agreed ("acceded to the editor's request so accept() and reject() return a boolean").
- `accept()` and `reject()` return `true` when they acted and `false`, changing nothing, when the
  change was resolved since it was listed. This extends Office JS, whose `accept()` and `reject()`
  return nothing. The Office JS subset still typechecks, since a method returning a value is
  assignable to one returning `void`. The shim passes the value through.
- For that to be true of every kind, `isCurrent()` decides for the kinds that passed before:
  - a `run` by its element being in its list;
  - a `mathRun` by its `w:ins` or `w:del` being in its run;
  - `tableProperties` by the table having any record (`hasTableRecords`);
  - a `group` by any of its pieces.
- **Two places where a list kept elements it had given up.** The measurement, run again checking
  each call's return, found a view that changed nothing but reported `true`. It was a deletion inside
  moved text in check 20's files 06 to 08, listed before `acceptAll`. Accepting the move carries the
  deletion out into the paragraph, and the second pass resolves it there. But the move's own list
  still held it, so the old view found its element there.
  - Unwrapping a revision (`unwrap`), a paragraph join (`joinWithNext`, both ways) and keeping an
    equation run's insertion now empty the list they move content out of, as `unwrapHolder` already
    did ("the holder keeps nothing").
- **A defect this found.** Resolving one listing first to last across a join left a change
  unresolved, silently. A deleted mark accepted takes the next paragraph's runs into its own. An
  insertion listed in the next paragraph was then unwrapped in that paragraph's old list, which was
  no longer in the document, and its `w:ins` stayed. Measured on `a49a898`: "One" with a deleted mark,
  then "Two " and an inserted "added". Accepting both in order gave "OneTwo added" with the `w:ins`
  still there and one change still listed.
  - `currentOwner` now looks first in the list its `PARENT` keeps, which a join relinks, and only
    then in the list the change was listed in.
  - `unwrap` goes through `currentOwner`, as `removeRevision` already did.
- **Measured again:**
  - every first call returns `true`; every stale call returns `false` and changes nothing, in any
    order and after either "all" verb;
  - `acceptAllRevisions` and `rejectAllRevisions` give the same trees and counts on the 488 files as
    before section 53;
  - the forward-order case resolves fully.
- **Tests:** the section's test asserts each return value, takes check 20's 06 for the nested
  deletion, and adds the forward-order case. Suite 876 passed; typecheck passed.

## 54. Comments as Word 365 resolves them: a comment whose range a resolution empties goes whole (2026-10-21)

*The port of docx4j CR-043 section 15 (its `d18693760` and `a8bc6cda9`, `VERSION_17_3_4`), scheduled by
Jason on 2026-10-21 ("do the comment-rule port, then CR-012 phase 2"). Implemented the same day, not
released.*

**What Word 365 does.** Section 38 item 1 had the outside form only from Word 2010 and Word 15: a
comment on inserted text whose range start, end and reference all lie outside the `w:ins` (this
package's form before 0.3.1, and a tracker's that wraps only the text). Those Words, rejecting all,
kept the comment and dropped its range markers, and so did `removeRevision`. Section 38 said current
Word on that form was unmeasured. Jason measured it in Word 365 (16.0) on 2026-10-21:
- Reject All of the editor's `review-for-word.docx` removed "Changed from arrears, as agreed." whole:
  markers, reference run and entry.
- Accept All and Reject All of docx4j-python's acceptance artefact 8 (a comment on inserted "second",
  every marker outside the `w:ins`): rejected, the comment went, and with it, the last, the comments,
  commentsExtended and commentsIds parts and `people.xml`. Check 32 had seen the comments part go the
  same way.
- docx4j-25's probes (docx4j CR-043 U21 to U23):
  - U21: Accept All of a deletion whose comment's markers lie outside the `w:del` removed the comment
    whole; a control comment stayed.
  - U22: one insertion rejected, which removes the document's only comment while a tracked deletion is
    left. The comment parts went and `people.xml` stayed.
  - U23: Reject All of two inserted paragraphs, commented whole (the range starts in the first and ends
    in the second), removed the comment.

docx4j followed (Jason, there: "follow Word 365"; and for U23 "fix Resolver.removeRevision to judge
the range across paragraphs").

**The rule, as ported** (`removeRevision`, `TrackedChange.mts`).
- A revision taken away with its content (an insertion rejected, a deletion accepted) makes a
  candidate of each comment whose range held it:
  - a range start inside it (Word's form);
  - a range start before it in its list, with the end after it or in another paragraph;
  - a range end after it, with the start in another paragraph.
- A candidate with its start and end in the revision's list goes whole once nothing with text is left
  between them: its markers and reference run at once, its entry when the comments are next read or
  the package saved (`pendingCommentRemovals`, as before).
- A candidate with its start and end in different lists is judged when the resolution ends
  (`settleSpanningComments`, from `resolving`), after the paragraph marks taken away have joined what is
  left. It goes whole when its start and end now stand in one list with nothing with text between
  them. docx4j's `Removals.removeCommentIfEmptied` does the same at its flush.
- A comment whose range still crosses a paragraph mark stays (docx4j's U24, not measured). So does one
  with text left in its range, and one whose range was empty before.
- Accepting an insertion or rejecting a deletion leaves the comment on its text, as before.

The outside branch of section 38 is gone. A file 0.3.0 wrote now loses such a comment whole on
reject, as Word 365 does, where Word 2010 and Word 15 kept it.

**The comment parts.** With the last comment a resolution takes away, the comments part and its
commentsExtended, commentsIds and commentsExtensible parts go, with their relationships; a part another
relationship still targets stays (`CommentParts.drop`). `people.xml` goes too where no tracked change
is left (`getAllTrackedChanges()` is empty), as U22 showed Word keeping it while a deletion was still
tracked.

**A departure: when the parts are decided.** docx4j decides at the end of its resolution. This package
removes a comment's entry later, when the comments are next read or the package saved, since the
comment parts are read asynchronously and `Body.acceptAll` is synchronous; the parts are decided then
(`flushPendingRemovals`, `Comment.mts`). The answer is docx4j's unless tracked changes are made or
resolved in between: a resolution that leaves a deletion tracked, followed by an accept of that deletion
before the save, drops `people.xml` here, and keeps it in docx4j.

**A defect this found: a removal created parts.** The entries went through `Comment.delete()`, which
first creates the commentsExtended, commentsIds and people parts a document lacks (`ensureAll`, which
an edit needs). So rejecting a comment's inserted text in a Word 2010 file, which has a comments part
alone, wrote three parts it never had. The editor's `measure-word2010.docx` rejected all was one; Word 15's
`measure-word15.docx` gained a commentsIds part. A resolution's removal now loads only the side parts
the document has (`CommentParts.loadExisting`, then `Comment.removeThread`). `delete()` is unchanged.

**The oracle.** The revisions goldens (CR-011) recorded only the tracked changes a resolution leaves,
so no comment answer of docx4j's had been compared. `RevisionsHarness` version 2 records each
resolution's comments as well: the comment parts left, the comments part's entries, and the ids of the
comment markers in the XML parts under `word/`. The test reads the same from the package as saved
(`test/revisions-parity.test.mjs`). The goldens were regenerated from docx4j `a8bc6cda9`, with six
fixtures added from docx4j's resources at that commit, the Word 365 files above: 96 goldens.
- Zero differences. Header fields and `comments` aside, none of the 90 goldens' answers moved.
- The code before this section differs from the new goldens on six fixtures, all in `comments`:
  `review-for-word` and Word 15's save of it, artefact 8, U21, U22 and U23.
- `a8bc6cda9` is on docx4j's `VERSION_17_3_4` but was not yet on GitHub (at `5c691fc1f`, before the
  rule). Until it is pushed, the weekly workflow, which builds GitHub's head, would record the old
  comments in those six and open a pull request. *Pushed 2026-10-21: GitHub's `VERSION_17_3_4` is
  `69af8cf42`, which holds `d18693760` and `a8bc6cda9` (and `198d015a3` and docx4j CR-052), so the weekly
  run builds the rule.*

**Before and after** on 564 files (this package's fixtures, the text extraction suite's, and every
`.docx` in docx4j-core-tests' resources), each through `acceptAllRevisions` and `rejectAllRevisions`,
saved: 15 of the 1,128 results changed, all of them comments.
- 11 are the rule: a comment removed whole where it was kept. These are `review-for-word` and its Word
  15 and Word 2010 saves, artefact 8 (its comment parts and `people.xml` gone), U21, U22 and U23, some
  in two copies.
- 4 are the defect: no side part created in `measure-word15.docx` and `measure-word2010.docx`, two
  copies each.

**Tests** (`tracking.test.mjs`), each failing on the code before:
- Word 365's Reject All of `review-for-word`, its Accept All and Reject All of artefact 8 (the comment
  parts Word kept, compared), and its Accept All of U21. Each compares the main body's paragraphs and
  each comment's text and range, since Word renumbers comments.
- U23 through `rejectAllRevisions` and `Body.rejectAll`. The same file with only the run insertions
  rejected (a `kinds` filter) keeps the comment, its range across the marks (U24).
- U22 through the one view's `reject()`: the comment parts go and `people.xml` stays. Through
  `rejectAllRevisions`, `people.xml` goes too, with the relationships. A read before the save flushes
  the removals. A Word 2010 shape with a comments part alone keeps that part alone.
- Section 38's tests were changed to the new rule: the outside form's comment goes, and a note's
  comment, the last, takes its part.

The suite: 1,008 tests pass; typecheck passes.

**Not ported here.** docx4j's `ResolvedView` (the text model's accepted and original views, its CR-046)
makes the same candidates, and judges a range across paragraphs without making the joins. It comes with
CR-012's views.

## 55. Word's table rule: a cell ends with a paragraph, as Word reads it (2026-10-22)

*Proposed 2026-10-22 (Jason: "make the new CR-002 section"), from docx4j-25's note of docx4j `18a3a31f4`
(`VERSION_17_3_4`, not yet on GitHub): its `docs/developer/word-table-rules.md` and
`org.docx4j.model.table.TableRules`. D1 to D4 decided the same day as recommended (Jason: "55.4 Decisions:
recommendations accepted."). D2's measurement came first, as ten regions added to check 52 (cases 86 to 95), and Jason
ran it the same day: Word never leaves a cell without its last paragraph, which keeps its properties (section 55.6), so
the repair takes that shape where an edit removed the paragraph. Implemented 2026-10-23 (Jason: "do the group 2 small
fixes"; section 55.7).*

### 55.1 The rule, as docx4j measured it

On Word 365, from twelve probes of 2026-10-22 and the editor's file of 2026-10-21. Nothing was probed here.
- **A cell holds a block.** This is the schema's rule (`CT_Tc`). Range markup alone, such as a `w:bookmarkEnd`,
  does not count.
- **A cell's last block, as Word reads it, is a `w:p`.** This is Word's own rule, beyond the schema. Word looks
  through block-level content controls (one or two deep) and custom XML elements. Of an `mc:AlternateContent` it
  reads one branch, the Choice whose `Requires` it understands or else the Fallback, and doesn't check the others.
  A cell ending in a table, directly or inside a control, opens as unreadable content (probes 02, 05, 09, 12).
- **Word's repair** appends an empty `w:p` to the cell, after any wrapper and never inside it. Where unwrapping
  left two tables adjacent, it merged them.
- **Word's own edits never break it.** Word refuses to delete a cell's last paragraph mark, or a mark before a
  table (docx4j CR-043, probes C08 and C09).

docx4j's `TableRules.endsWithParagraph(contents)` decides as Word reads, and `endWithParagraph(tc)` makes Word's
repair, once, and nothing where the rule holds. Its writers of cells call the second (`UnequalColumns`), and its
two OpenDoPE stylesheets do the same in XSLT. `TableRulesTest` holds the twelve probes. The editor checks the
rule in its own model (its ED-005 section 12.109).

### 55.2 What breaks it here

Measured 2026-10-22 on `a85421d`'s build. Each edit ran on a new table's cell holding either one paragraph (p) or
a nested table then a paragraph (tp). The saved `word/document.xml` was then read for each cell's last block,
through controls. Nothing was opened in Word.

| Edit | The cell after |
|---|---|
| `cell.body.insertTable(…, 'End')` (p), untracked, and tracked whether accepted or not | ends in a `w:tbl` |
| `Paragraph.delete()` of the cell's only paragraph (p) | holds no block |
| `Paragraph.delete()` of the last paragraph, after a nested table (tp) | ends in a `w:tbl` |
| `cell.body.clear()` (p and tp) | holds no block |
| `cell.body.insertXml(tbl, 'End')`, `cell.body.insertOoxml(tbl, 'Replace')`, and `Range.insertOoxml(tbl, 'Replace')` on the cell's paragraph (p) | ends in a `w:tbl` |
| `ContentControl.delete(false)` of `cell.body.insertContentControl()`'s control (p) | holds no block |
| `ContentControl.delete(false)` of a control around the last paragraph, after a nested table (tp) | ends in a `w:tbl` |
| The XHTML pass (CR-005 section 8) on a cell's block control whose markup ends in a table | `w:sdt` with a `w:tbl` last (probes 05 and 12's shapes) |
| The `html` module's conversion of a `<td>` whose last child is a `<table>` | the new cell ends in a `w:tbl` |

These keep it:
- `insertTable(…, 'Start')`;
- deleting the last of two paragraphs;
- `Range.delete()` of the only paragraph's whole range;
- `cell.value = ''`;
- `ContentControl.clear()`;
- deleting a nested table, or wrapping it in a control;
- under tracking, `Paragraph.delete()` of the cell's last paragraph, or `Body.clear()`, then Accept All;
- under tracking, `insertTable(…, 'End')` or `insertParagraph(…, 'End')`, then Reject All.

A tracked `Paragraph.delete()` of a cell's last paragraph marks its mark deleted, which Word never writes. Accept
All here then keeps a paragraph.

A file that breaks the rule from elsewhere stays as it was read. An untouched part is copied byte for byte, and a
re-marshalled one is written as read.

### 55.3 Proposal

- **`src/model/content/tableRules.mts`:** `endsWithParagraph(items)` and `endWithParagraph(tc)`, docx4j's names
  and rule. The last block is found past range markup. A block-level `w:sdt` and `w:customXml` are looked through,
  and an `mc:AlternateContent` through `selectedBranchOf`'s branch (`READ_UNDERSTOOD_PREFIXES`, as every reader
  here takes it). `endWithParagraph` appends an empty `w:p` to the cell, after any wrapper, with `PARENT` linked.
- **The edits call it** on the cell they changed, found up the `PARENT` chain past controls, custom XML and
  branches (none where the container isn't in a cell). The callers are:
  - `Body.insertTable`, `insertXml`, `insertOoxml` and `clear`;
  - `Paragraph.delete`;
  - `Range.insertOoxml`;
  - `ContentControl.delete`;
  - the XHTML pass;
  - CR-014 phase 2's joins and deletions across a table, when they come.
- **The `html` module** ends each cell it builds with a paragraph. It builds its own block model before any `w:tc`
  exists, so this is its own one-line check, not `tableRules.mts`.
- **Under tracking the appended paragraph is plain**, not marked inserted. Word's repair writes it so, and in Word
  a cell's end mark is always there, so nothing was inserted.
- **Every branch:** a mutator that writes every branch of a kept `mc:AlternateContent` (CR-013 phase 3) still
  checks only the branch Word reads, as docx4j does. The repair goes after the element, in the cell.

Section 55.6 revises this: where Word keeps the cell's last paragraph, the edits keep it too, rather than append a new
one.

### 55.4 Decisions

All four were decided 2026-10-22 as recommended (Jason: "55.4 Decisions: recommendations accepted.").

1. **D1, at the edit or at the save** (decided: at the edit). Recommended: at the edit, as docx4j does ("new code that builds or
   rewrites cells calls it before saving"). A pass at the save would also repair cells no edit touched. It would
   leave the views out of step with the tree until the save, and break a caller's expectation that what it reads
   is what is saved.
2. **D2, Word's repair or Office JS's edit** (decided: measure first, then follow Word). Office JS's edits here are
   unmeasured.
   - For `Paragraph.delete()` of a cell's last paragraph, Word can't take the cell's end mark. So Office JS
     probably empties that paragraph and keeps its properties: its style, and its numbering. The repair gives a
     new paragraph with none.
   - For `insertTable(…, 'End')` both probably give an empty paragraph after the table.
   - `clear()`, `insertOoxml(…, 'Replace')` and `ContentControl.delete(false)` are open the same way.

   Recommended: measure six cases in Word first, and follow Word where it differs from the repair. They are
   `insertTable(…, 'End')` in a cell; `Paragraph.delete()` of a cell's only paragraph, and of its last after a
   nested table; `Body.clear()` of a cell; `insertOoxml(table, 'Replace')` in a cell; and `ContentControl.delete(false)`
   of a control holding a cell's content. Check 52 hasn't run, so six regions added to it would cost no extra run
   (Jason's call); otherwise a check 53. *Added to check 52 (cases 86 to 95, `test/README.md`): the six untracked,
   and `insertTable(…, 'End')`, both `Paragraph.delete()` cases and `Body.clear()` tracked as well, which test
   section 55.3's plain paragraph under tracking. The cell's paragraph is a list item, so whether Word keeps its
   properties shows.*
3. **D3, cells in inserted content** (decided: repaired too). `insertXml` and `insertOoxml` take the caller's markup as given, and its
   tables' cells may break the rule. Recommended: repair those cells as well. docx4j has new cells repaired by
   whoever builds them, and Word's own `getOoxml` keeps the rule, so nothing changes for it.
4. **D4, a file that already breaks it** (decided: left as it is). Recommended: left as it is unless an edit touches the cell (section
   55.2's last paragraph). No repair verb is proposed; docx4j has none either.

### 55.5 Tests and size

- `endsWithParagraph` over docx4j's twelve probe shapes, its no-block case and its range-markup cases, ported
  from `TableRulesTest`.
- `endWithParagraph`: appended once, after the wrapper, and not where the rule holds.
- Each edit in section 55.2's table, failing on the code before.
- A sweep of every `.docx` here and in docx4j's test resources through the edits, before and after, differing
  only where a cell was repaired.

Half a day to a day, after D2's measurement.

### 55.6 D2's answer: check 52, cases 86 to 95 (2026-10-22)

Jason ran check 52 on Word 365 (16.0.20326.20232) the same day. `test/README.md` check 52 has the run, and
`test/fixtures/check52/52-ranges-word365-run.json` the JSON. Word's saves aren't back yet, so what follows is what
Office JS reads, not the markup. Each cell held a list item (List Paragraph, numbered `1.`, underlined).

**Word never leaves a cell without its last paragraph, and keeps that paragraph's properties.**
- `Paragraph.delete()` of the cell's only paragraph leaves it empty, still a numbered List Paragraph. Of the last
  paragraph after a nested table, the same.
- `body.clear()` of the cell: the same.
- `ContentControl.delete(false)` of a control around the cell's paragraph: an empty paragraph in that paragraph's
  properties stays, outside any control.
- `body.insertOoxml(table, 'Replace')`: the inserted table, then the cell's paragraph, emptied, numbered `1.`.
- `body.insertTable(…, 'End')`: the table after the cell's paragraph, then an empty paragraph in that paragraph's
  properties, numbered `3.`. The new table's own paragraph takes them too (`2.`).
- **Under tracking**, `Paragraph.delete()` and `body.clear()` delete the cell's last paragraph's text, not its mark:
  one `Deleted` change, `LIST90A LIST90B`. This package marks the mark deleted (section 55.2), which Word doesn't.
  `insertTable(…, 'End')` is one `Added` change of the table and a mark.

**So the edits follow Word, not the open-time repair** (D2 as decided):
- an edit that would take the cell's last paragraph keeps it, emptied, its `w:pPr` kept: `Paragraph.delete()`,
  `Body.clear()`, `ContentControl.delete(false)`, and `insertOoxml` and `insertXml` with `'Replace'`;
- under tracking, those delete the paragraph's content and leave its mark unmarked;
- `insertTable(…, 'End')` adds an empty paragraph after the table, with a copy of the cell's last paragraph's `w:pPr`.
  `insertXml` and `insertOoxml` at `'End'` do the same where what they insert ends in a table (not measured; by
  `insertTable`'s answer);
- what no measured edit covers keeps docx4j's repair, an empty `w:p` after any wrapper: a cell the `html` module builds,
  the XHTML pass, and D3's cells inside inserted content.

**Word's saves** (the same day) show the markup. The kept paragraph's `w:pPr` is kept whole (`w:pStyle`, `w:numPr`).
Tracked, `Paragraph.delete()` and `body.clear()` put the text in `w:del` and leave the mark unmarked.

`insertTable(…, 'End')` splits the cell's paragraph, the table between the halves. The first half, which keeps the
text, gains its last run's `w:u` as mark properties. Under tracking that first half's mark is the inserted one, with the
table's rows, and the empty paragraph after the table is the cell's own mark, unmarked. So "the appended paragraph is
plain" (section 55.3) holds in Word's terms: what is inserted is the mark before the table. Accept All leaves every cell
ending in its paragraph. The table's own paragraph taking the cell paragraph's properties is `insertTable`'s, wherever it
inserts, and is not this section's: noted, not scheduled.

### 55.7 Implemented (2026-10-23)

**`src/model/content/tableRules.mts`** is docx4j's `TableRules`: `endsWithParagraph(items)` and `endWithParagraph(tc)`,
its names and rule, exported. The last block is found past range markup, through block-level controls and custom XML,
and through the branch of a kept `mc:AlternateContent` a reader takes (`selectedBranchOf`); docx4j's `lastBlock` counts
the same five kinds as blocks. `endWithParagraph` returns the paragraph it appended, so that a caller can give it a
`w14:paraId`. Beside them, for the edits: `paragraphEndOf` (the paragraph a cell ends with, and its list), `wrappingCellOf`
(the cell a container is in, up `PARENT` past the wrappers) and `endCellsWithParagraphs` (D3, every cell of a list of blocks).

**The edits keep the rule as section 55.6 has Word keep it:**
- `Paragraph.delete()` of the paragraph a cell ends with, where removing it would leave the cell without one, empties
  it and keeps its properties (cases 88 and 89). Tracked, it deletes that paragraph's text and leaves the mark unmarked
  (cases 90 and 91), wherever it stands in the cell: Word never marks a cell's last mark deleted. Where the paragraph
  before it ends the cell, it goes, as before.
- `Body.clear()` keeps the paragraph the cell ended with, emptied, outside any control it was in (case 92); tracked,
  through `Paragraph.delete()` (case 93). `insertText(…, 'Replace')` and `TableCell.value`, which put in a paragraph of
  their own next, clear as before (`clearContent(false)`): one paragraph, untracked and tracked.
- `Body.insertOoxml(…, 'Replace')` with content ending in a table puts it before the kept paragraph (case 94). Content
  ending in a paragraph replaces the cell's paragraph, as before; Word wasn't measured with one.
- `ContentControl.delete()` of a block control holding the paragraph a cell ends with leaves that paragraph, emptied,
  where the control was (case 95).
- A table after the paragraph a cell ends with, in the cell's own content (`insertTable(…, 'End')`, `insertXml` and
  `insertOoxml` at `'End'`, or `'After'` that paragraph), splits it at its end as `splitAtEnd` does (CR-002 section 60.8),
  the table between the halves (`keepCellMarkLast`, cases 86 and 87). Its first half's mark takes the formatting of the
  text before it (case 86's `w:u`) and, tracked, is the inserted one. The properties as they were go after the table, in
  an empty paragraph, unmarked. Unlike `splitAtEnd`, the paragraph keeps its text, not its mark. A view of it, such as
  the `Range` that `Range.insertOoxml(table, 'Replace')` then empties, still holds it. Accept All keeps the three blocks,
  and Reject All gives the one paragraph back.
- Everything else goes through `Body.insertElement`, which ends a cell it left without a paragraph with docx4j's repair:
  an empty paragraph after any wrapper, plain under tracking. That covers a table at the end of a control's content in a
  cell, a broken cell an edit touches (D4), and the edits no Word case measured. D3: `insertElement` repairs the cells of
  what goes in before it goes in, so under tracking the repair is part of the insertion. So does the XHTML pass, after a
  cell's block control takes markup ending in a table. The `html` module ends a cell whose last child is a table with an
  empty paragraph, in `cellFrom` and again in `blocksToXml`.

**Held to Word.** `ranges.test.mjs` now runs check 52's cases 86 to 95 with the rest, through the Word shim, against
Word's run, its save and its Accept All. Phase 2's tests had stopped at case 85. Cases 88 to 95 are Word's in all three
(89, 91 and 94 once Word's `Other` is read as section 57 says). Cases 86 and 87 are Word's but for one line, the new
table's own paragraph. Word gives it the cell paragraph's properties, `List Paragraph`, numbered `2.`, which is
`insertTable`'s wherever it inserts and isn't followed (section 55.6). The other difference is case 94's returned value:
Office JS's `Body.insertOoxml` returns a `Range`, and this package returns the views of what went in (phase I).

**Tests.** `test/table-rules.test.mjs` (7) ports docx4j's `TableRulesTest` (the twelve probes, no block, range markup,
the repair once after the wrapper). It also has each edit of section 55.2's table on a cell holding a paragraph and on one
holding a nested table and then a paragraph, untracked, tracked, accepted and rejected; D3; D4; and the edits that kept the
rule. All seven fail on `906d5e3`'s build. `html.test.mjs` and `html-binding.test.mjs` have a test each for the two
conversions.

**Sweep.** 602 documents: `test/fixtures`, `test/text-extraction` and docx4j's `docx4j-core-tests` resources. Each
top-level cell of each body took four edits, each edit on a fresh load, on `906d5e3`'s build and on this one. The edits
were deleting the cell's last paragraph, untracked and tracked; `clear()`; and `insertTable(…, 'End')`. That is 4,097
cells per edit:
- Untracked delete, `clear()` and the table: each cell that changed (3,976, 4,031 and 4,031) is one the old build left
  without a paragraph, and no cell ends without one now.
- Tracked delete: each of the 3,621 cells that changed differs only by the cell's last mark, no longer marked deleted.
- The edits each build refused are the same ones (66 to 476, read-only boxes and the like).

`npm test`: 1,485 pass.

## 56. A bound date is its nominal date, whatever the time zone (2026-10-22)

*Opened and fixed 2026-10-22 (Jason: "open it as CR-002 section 56 and fix it"), from docx4j-25's note of docx4j
`f62314d3b` (`VERSION_17_3_4`, not yet on GitHub). Implemented, released in 0.6.0.*

**The rule.** docx4j measured it in Word (not measured here): a stored date's nominal day is shown whatever its zone
marker, so `2026-10-22T00:00:00Z` shows 22 October everywhere. Word itself writes a picked date's `w:fullDate` as the
nominal date with a `Z` (`2026-10-22T00:00:00Z`).

**The defect.** Probed 2026-10-22 on `a85421d`'s build: a date picker with `w:dateFormat` `d MMMM yyyy`, bound to each
value, under three time zones.

| Value | UTC | Australia/Sydney | America/New_York |
|---|---|---|---|
| `2026-10-22T00:00:00Z` | 22 October | 22 October, `w:fullDate` `2026-10-21T13:00:00Z` | 22 October, `w:fullDate` `2026-10-22T04:00:00Z` |
| `2026-10-22` | 22 October | 22 October | **21 October** |
| `2026-10-22T00:00:00+05:00` | **21 October** | 22 October, `w:fullDate` `2026-10-21T19:00:00Z` | **21 October** |

`2026-02-30` showed as 2 March 2026.

**The cause.** Three local times against one UTC.
- `dateOf` stripped a trailing `Z`, then parsed with `new Date()`. That read a date and time as local, a date alone as
  UTC, and an offset as given.
- `formatDate` formatted the result's local fields.
- `DatePickerContentControl.fullDate` writes and reads UTC fields, so `w:fullDate` was shifted by the machine's offset.
- The reverse, `updateFromContentControls`, wrote `w:fullDate`'s date back through local fields (`isoOf`). That undid
  the shift, which is why the one test of the round trip, on `invoice2013.docx`, passed in every zone.

**The fix** (`bindings.mts`): a bound date is its nominal date throughout, a `Date` whose UTC fields are the fields as
written.
- `dateOf` reads the fields itself (a date alone, with a time, with seconds' fractions) and ignores a `Z` or an offset.
  A date that doesn't exist (`2026-02-30`) is not a date, and the value is shown as written.
- `formatDate` formats the UTC fields (`Intl` with `timeZone: 'UTC'` for the names). It is exported, so this is a
  visible change: `formatDate(pattern, control.datePickerContentControl.fullDate)` now gives the day `w:fullDate` holds
  in every zone, where it was a day off in some. A caller holding a local date passes
  `new Date(Date.UTC(year, month, day))`.
- `isoOf` writes the UTC fields, so the reverse writes the same nominal date: `2026-10-22T00:00:00`.
- `w:fullDate` is the nominal date with a `Z`, as Word writes it.

**Tests** (`customxml.test.mjs`), both failing on the code before:
- Seven value forms (a `Z`, none, a date alone, `+05:00`, `-08:00`, a fraction, a space for the `T`), each bound under
  five time zones (UTC, Australia/Sydney, America/New_York, Pacific/Kiritimati at +14, Pacific/Pago_Pago at -11), the
  zone switched in the process through `process.env.TZ`. Each shows `Thursday, 22 October 2026` with its time, its
  `w:fullDate` is that date with a `Z`, the reverse writes `2026-10-22T…` back, and `formatDate` of `fullDate` gives
  22 October.
- `22/10/2026`, `2026-02-30`, `2026-10-22Tnoon` and `soon` are shown as written, with no `w:fullDate`.

1,137 tests pass, and pass again with `TZ=America/New_York`; typecheck passes.

docx4j-25's other two rules of the same note hold here already: a drop-down or combo box bound to a value
(`applyBindingTo` shows the matching item's `w:displayText` and sets `w:lastValue` to the value), and an empty
`w15:repeatingSection` left as it is (the binding pass skips containers, and an inner control whose XPath selects
nothing is skipped).

## 57. A departure: a paragraph after a nested table reads its own style (2026-10-22)

*Recorded at Jason's word, 2026-10-22 ("record difference 1 as an intentional departure somewhere"), from check 53
(`test/README.md`; CR-014 section 9.7). An intentional departure from Office JS: nothing changes in the code.*

**What Word does.** Office JS reads the style of a paragraph that follows a nested table in a table cell as `''`,
its `styleBuiltIn` `Other`, unless the paragraph is Normal. This is so for `Paragraph.style` and for its range's
`style` alike. Measured on Word 365 (16.0.20326.20232):
- check 53: a list item and a heading after a nested table read `Other` (cases 10 and 12). A plain paragraph after
  one reads `Normal`, and a paragraph before one reads its own style (cases 11 and 14);
- check 52: the list items after a nested table read `Other` too (TC2's reads, and cases 89, 91 and 94).

Nothing in the markup explains it: the paragraph's `w:pStyle` is its style, as Word's own saves keep it (check 52's
`52-ranges-word365.docx`).

**What this package does, and why.** `Paragraph.style`, `styleBuiltIn` and `Range.style` read the paragraph's style
as its `w:pStyle` gives it (`List Paragraph`, `Heading 1`), wherever the paragraph stands. Following Word would hide
a style the paragraph has, and a caller reading a heading's style to build an outline, or a list item's to find its
list, would lose it. The answer is the one Word itself writes and shows in its Styles pane.

**Held by:** `test/ranges.test.mjs` asserts the difference on both checks, as it stands. TC2 in check 52's reads,
cases 89, 91 and 94 in its report, and cases 10 and 12 in check 53's all read Word's `Other` against this package's
style. If Word's answer is ever followed, those assertions are where it shows.

## 58. A paragraph's tracked changes are its parts of each change (proposed 2026-10-22)

*Opened from check 53 (`test/README.md`; CR-014 section 9.7), at Jason's word, 2026-10-22, to schedule later. Nothing
implemented.*

**What Word does.** Office JS's `paragraph.getTrackedChanges()`, and the same paragraph's whole range's, list the
part in that paragraph of each change across paragraphs. Measured on check 53 (Word 365), in both views:
- case 25, a deletion from a heading through its mark into the next paragraph: the heading lists `HEAD25B\r`, and the
  next paragraph `BODY25A `;
- case 30, a wholly deleted paragraph, which lists no change at all. The region's listing has it, as one deletion.

**What this package does.** The paragraph's listing (`trackedChangesOfParagraph`) lists `HEAD25B\r` for the heading,
nothing for the next paragraph, and the deleted paragraph's change for that paragraph. A range across paragraphs
lists the story's changes, whole, as Word does (CR-014 phase 1).

**Proposal.** A paragraph's listing is the story's changes, each cut to the paragraph: a view of the change's pieces
there, with its own text and range, accepted or rejected with the whole change.
- To decide: whether a part resolves the whole change, as Word's Accept on a selection does, or only itself. That
  needs a check: Word's `accept()` on a paragraph's part.
- Case 30's empty listing is to be measured again before following it, since it hides a change in its own paragraph.

*Both are in check 58 (`test/README.md`, written 2026-10-23 at Jason's word, "one check 58 first"; not run). Cases 1 to
5 cover a paragraph's listing: a wholly deleted paragraph again, two in a row, by two authors, a deleted text with its
mark kept, and an inserted paragraph. Each paragraph's listing is read, and its whole and content ranges'. Cases 14 to 19
accept or reject the first change paragraph 1 or 2 of a deletion or insertion through a mark lists. Through the Word
shim, this package lists the deleted paragraph's change in its own paragraph. It lists nothing in the paragraph after the
mark, and resolves paragraph 1's part alone.*

**Size:** one day, with the check; the revisions goldens (CR-011) list the story, not paragraphs, so none moves.

### 58.1 Check 58's answers (2026-10-23)

Jason ran check 58 the same day (`test/README.md` check 58: Word 365, both views, an Edit run; no repair). A paragraph's
listing:
- Lists its change: a wholly deleted paragraph, in its own paragraph (case 1; check 53's case 30, of the same shape,
  listed none), and an inserted paragraph (case 5).
- Lists nothing: two deleted paragraphs in a row, one author's or two (cases 2 and 3), and a paragraph whose text is
  deleted and whose mark isn't (case 4). Case 3's region lists only the first author's deletion.
- A change through a mark, deleted or inserted, is listed by its first paragraph and not by the next, in every run
  (cases 14 to 19), where check 53's case 25, built the same way, listed the next paragraph's part too.

A content range lists a change cut to it, the mark left out (case 5's `NEW5A NEW5B`). Accepting or rejecting a
paragraph's part resolves that part only (cases 14 and 16), as this package does.

**Decided** (Jason, 2026-10-23: "Agree with recommendations K1 to K6"):
- **K1, the paragraph listing: kept.** Word's listing isn't the same for two files of the same shape, and lists nothing
  in three of check 58's shapes. This package's listing (a change listed by the paragraph it starts in, a deleted
  paragraph by its own) is Word's in cases 1, 5 and 14 to 19. Section 58's proposal, each paragraph listing its part
  of every change, is not implemented. `readers.test.mjs` pins this package's listing against Word's JSON for cases 1
  to 5 and 14 to 19, so that a Word run that answers otherwise shows as a test difference. The differences it lists are
  cases 2 and 3 (Word lists nothing in either deleted paragraph, and case 3's region only the first author's deletion)
  and case 4 (Word lists nothing for a paragraph whose text alone is deleted).
- **K2, a range's listing cut to the range: not now.** It needs the views of a change's parts that the proposal
  described. Recorded as a difference (case 5's content range).

## 59. `Font` reads where runs differ within a paragraph, and an automatic colour (proposed 2026-10-22)

*Opened from checks 52 and 53 (CR-014 sections 9.4 and 9.7), at Jason's word, 2026-10-22, to schedule later. The types
decided 2026-10-23 (Jason: Office JS's types kept), and implemented the same day (section 59.1), all but the theme colour,
which is CR-008 phase 2's.*

**What Word does** (Word 365, checks 52 and 53):
- **Runs that differ.** A range or a paragraph whose runs differ reads `null` for that property (`bold`, `italic`,
  `size`), `''` for the name, the colour and the highlight, and `Mixed` for the underline. Within one paragraph too:
  check 53 case 8 (`italic` `null`), case 31 (`color` `''`, `highlightColor` `''`), and 39 of check 52's paragraph
  reads.
- **An automatic colour** reads `#000000` (every run with no colour in check 53).
- **An empty paragraph** reads its mark's run properties (check 52, case 60: `bold` `false` from `w:pPr/w:rPr/w:b
  w:val="0"`, over Heading 1's bold).
- **A theme colour** resolves through the theme: Heading 1's `w:color w:val="365F91" w:themeColor="accent1"
  w:themeShade="BF"`, over the created package's Office 2023 theme (accent1 `156082`), reads `#0F4761`.

**What this package does.** `Font` reads the first run's effective properties (CR-001 Phase B, which said Office JS
did so; it doesn't where runs differ). An automatic colour reads `''`. An empty paragraph reads its style's.
`w:val` is read where a theme colour is given. A range across paragraphs already reads `null` where runs differ
(`MixedFont`, CR-014 phase 1).

**Proposal.**
- `Font` over a range or a paragraph reads as `MixedFont` does: every run in scope, `null`, `''` or `Mixed` where they
  differ. `getFont({ direct: true })` reads the same way over direct properties.
- An automatic colour (`w:val="auto"`, or none) reads `#000000`.
- An empty paragraph reads its mark's run properties (`w:pPr/w:rPr`).
- The theme colour is CR-008 phase 2's (its resolver, of which `Font.color` is a named consumer). Check 53's answer
  is recorded there.

**To decide:** `Font`'s getters are typed `boolean` and `number`, as Office JS's are, though both return `null`.
Either the types stay (a caller's `if (font.bold)` reads `null` as false, as it does in an add-in), or they widen to
`boolean | null`, which `test/office-js-subset.ts` would then say too.

**Size:** one day. The parity goldens compare the `PropertyResolver`, not `Font`, so none moves; `content.test.mjs`'s
font reads are checked one by one.

### 59.1 Implemented (2026-10-23)

**Decided** (Jason, 2026-10-23, as recommended): the getters keep Office JS's types, `boolean` and `number`, and
return `null` at run time where the runs differ, as Office JS's do and as `MixedFont` already did. `test/office-js-subset.ts`
stays a copy of `@types/office-js`.

**`Font`** (`src/model/content/Font.mts`) reads each run in scope, not the first, and a property where they differ as
`MixedFont` read one across paragraphs: `null`, `''` for the name, the colour and the highlight, and `Mixed` for the
underline. `MixedFont` is now `Font` with its own readings and writes; its rule is no longer a copy.
- **Which runs.** A paragraph's read takes the runs of `Paragraph.text` (`getRange('Content').runs`): Word's default
  view, so a deleted run and an equation's math runs aren't read. A write still goes to every run (`runsOf`), as before.
  A range within one paragraph reads `Range.runs`, as it did.
- **No run.** A paragraph with no text reads its mark's run properties (`markHolderOf`: `w:pPr/w:rPr` without the
  mark's revisions), and so does a range holding the mark and no run, an empty paragraph's whole range. A collapsed range
  reads the paragraph's style, as before.
- **An automatic colour.** `w:val="auto"`, or no colour anywhere, reads `#000000` in the effective view (`readingOf`,
  which `MixedFont`'s readings share). The direct view (`getFont({ direct: true })`) still says what is written: `''`
  where nothing is, `auto` where that is.
- **The theme colour** isn't here: Heading 1's `w:color w:val="365F91" w:themeColor="accent1" w:themeShade="BF"` still
  reads `#365F91`, where Word reads `#0F4761` through the theme. That is CR-008 phase 2's resolver.

**Held to Word.** `ranges.test.mjs` now compares the fonts it had set aside:
- Check 53: cases 8 (`italic` `null`) and 31 (`highlightColor` `''`) read as Word does, and every colour too, the
  automatic ones `#000000`, but cases 3 to 5's theme colour.
- Check 52: each paragraph's `bold`, `italic` and `underline` are compared in all three tests, on Word's save, in the run
  and after Accept All. They were stripped before. Read on Word's save, every paragraph's font is Word's, case 60's empty
  paragraph's `bold` `false` from its mark among them. The run's tracked cases are compared without their fonts, as
  without their text: Word's run was in All Markup, and its reads take the deleted runs in. What's left is Word's own:
  - the bold run of five spaces Word fills an emptied control with (section 9.4: case 13, and 26 accepted);
  - its extra empty paragraph in a control (cases 60 and 66);
  - the new table's paragraph (cases 86 and 87, section 55.7).

**Tests.** In `content.test.mjs`, the font test reads a paragraph whose runs differ as `null`, `''` and `Mixed`, and
reads the name where they agree. A new test covers the automatic colour, a paragraph with no text reading its mark, a
collapsed range reading the style, and a deleted run left out of the read. `table-context.test.mjs`'s nested-table
paragraph reads `#000000`, where it read `''`. `npm test`: 1,486 pass.

## 60. Office JS's characters written back: each becomes the element it reads as (proposed and decided 2026-10-23)

*Reported 2026-10-22 by docx4j-python (session `docx4j-python-cd`), from its CR-013 draft (section 2.5 item 3,
`e87d15d`); confirmed here at `87bbb38`. Written at Jason's word, 2026-10-23 ("CR-002 section: please write"); D1 to D5
decided the same day as recommended (section 60.1). Nothing implemented.*

**The defect.** Since CR-012 phase 4, `Paragraph.text` reads Word's character stream (check 48). A `w:br` reads as
U+000B (of type page U+000C, column U+000E), a `w:cr` as U+000D, the non-breaking and optional hyphens as U+001E
and U+001F, and a note reference as U+0002. No writer maps them back: each puts what it is given into a `w:t`. Six of
them, like every C0 control but tab, line feed and carriage return, are not XML 1.0 characters, so the saved part is
not well-formed XML and a conforming parser must refuse it. This package's own load accepts it, which is why no test
saw it. Writing back a read is the common case: `p.text = p.text.toUpperCase()` on a paragraph holding a line break,
or a search hit's text put back with `insertText`.

Measured on `dist/` at `87bbb38`: `x<c>y` through each writer, saved, and loaded again.

| Writer | U+000B, U+000C, U+000E, U+001E, U+001F, U+0002, U+0001 | `\t` | `\n` | `\r` |
|---|---|---|---|---|
| `insertText` at every location, tracked or not (`Paragraph.splice`; so `Range.insertText`, `replaceText`, and a `Replace` across paragraphs) | in the `w:t`: not XML | in the `w:t` | in the `w:t` | in the `w:t`; it reloads as `\n` |
| `Paragraph.text =`, `Paragraph.insertParagraph`, `Body.insertParagraph` (through the objects package's `r()`) | in the `w:t`: not XML | `w:tab` | `w:br`, which reads as U+000B | in the `w:t`; it reloads as `\n` |
| `insertComment` | in the `w:t`: not XML | `w:tab` | a new paragraph | in the `w:t`; it reloads as `\n` |

From the code, not the probe: `Comment.content =` makes a paragraph of `\r` too. A run control's `insertText` into
an empty control, and a block control's `insertParagraph` before or after it (`paragraphElement`), put every
character in the `w:t`, `\t` and `\n` included. What Word makes of a `\t` or `\n` inside a `w:t` is not measured.

**The same in a custom XML part.** `updateFromContentControls`, and a bound control's own `insertText` (`syncBoundNode`),
write the control's `text` into its node. A bound control holding a `w:br` (docx4j's binding writes one between a
multi-line value's lines) puts U+000B in the node, and the saved custom XML part is not well-formed either (measured on
`invoice.docx` at `87bbb38`). This one is a regression of CR-012 phase 4 (`9307bdb`, unreleased): `ContentControl.text`
read `textOf` before it, which gives `\n` for a break and U+2011 and U+00AD for the hyphens, all XML characters.

**docx4j-python's design** (its CR-013 Q2, section 4.1, at `e87d15d`) is "so that a write reads back as the item it
read":
- U+000B a `w:br`, U+000C a page break, U+000E a column break, U+000D a `w:cr`;
- U+001E a `w:noBreakHyphen`, U+001F a `w:softHyphen`;
- `\t` a `w:tab`, and `\n` a `w:br`, as python's writers do now;
- U+0002 refused, since no text makes a note;
- `(` and `0` (what a `w:sym` and a `w:ptab` read as) stay ordinary text, so writing those back is lossy.

Its save refuses such a character today, but through lxml's serializer, not a guard of its own: a `Docx4JException`
with no code ("Problem saving part /word/document.xml: All strings must be XML compatible"), far from the write. It
asked to be told if this package settles it differently, so that the two engines agree.

**Decided there** (its CR-013, `b435aad`, 2026-10-23; docx4j-python's reply the same day):
- the map above, in every text writer (this section's D1);
- U+0002 and the other characters XML 1.0 excludes (U+0000 to U+0008, U+000F to U+001D, U+FFFE, U+FFFF, a lone
  surrogate) refused at the write, before anything changes, with `ContentError` code `text.not_writable` (D2's set,
  in its own codes' convention, CR-003's dotted strings);
- lxml's refusal at save kept behind that (D3);
- a bound control written back in `text_of`'s characters, a break `\n` and the hyphens U+2011 and U+00AD, since its
  Phase A moves `control.text` to Office JS's characters too (D4).

**Proposal.**
1. **One map, the reader's in reverse,** beside `officeItemText` in `tree.mts`. A text becomes run items: a `w:t` for
   each plain stretch, and for U+000B, U+000C, U+000E, U+000D, U+001E, U+001F and `\t` the element that reads as that
   character; `\n` a `w:br`.
   - Every character is one item and reads back as one character, so the offsets of the `Range` a writer returns
     don't move.
   - Each reads back as itself, except `\n`, which reads as U+000B.
2. **Every text writer uses it:**
   - `Paragraph.splice`: every `insertText`, untracked and in its `w:ins`; `replaceText`; a `Replace` across
     paragraphs;
   - `spanEdits.mts`'s two new runs;
   - `Paragraph.text =` and the two `insertParagraph`s;
   - a control's `insertText` into an empty control, and its block `insertParagraph`;
   - comment text.

   Plain text keeps today's edit of the `w:t` in place. Text holding a mapped character splits the `w:t` there and
   puts the items in the same run, with its properties. The objects package's `r()` keeps its own contract (`\t` and
   `\n`), and the writers here stop handing it a caller's text.
3. **Refused before anything changes:** U+0002, and every other character XML 1.0 excludes (the other C0 controls,
   U+FFFE, U+FFFF, an unpaired surrogate). The error's `code` is Office JS's `InvalidArgument`.
   - So `p.text = p.text` on a paragraph holding a note reference throws, as python's does. The note can't be made
     from text, and dropping its reference silently would lose the note.
4. **A guard at save.** `XmlPart` and `DefaultXmlPart` refuse to write a part holding such a character, naming the
   part, the code point and its offset, as lxml's serializer does for python.
   - It covers what the writers don't: an attribute (a comment's author, a control's tag or title, a picture's alt
     text), a `CustomXmlNode` value, a caller's own edit of the tree.
   - A part copied from the source isn't serialized again, so it isn't scanned.
   - A file written with such a character before the fix still loads, and `p.text = p.text` repairs it through the
     map.
5. **A bound control's value in docx4j's characters.** `updateFromControl` takes the control's text from `textOf`, as
   before CR-012 phase 4: every break `\n`, which the binding's `runsForValue` turns back into a `w:br`; the
   hyphens U+2011 and U+00AD. A note reference gives nothing there, and isn't refused.

**Check 55: what Word does.** What Office JS's writers do with these characters is not measured; check 48 measured
only the reads. One Script Lab run in Word 365:
- `insertText('x' + c + 'y', 'End')` for each of `\t`, `\n`, `\r`, `\r\n`, U+000B, U+000C, U+000E, U+001E, U+001F,
  U+0002 and U+0001;
- after each, the paragraph's `text`, the body's paragraph count, and the paragraph's OOXML;
- the same through `insertParagraph` and `comment.content`;
- what Word throws for U+0002 and U+0001, if it throws;
- a bound multi-line plain-text control given `'x\u000By'`: what its custom XML node then holds.

If Word makes a paragraph of `\n`, `\r` or `\r\n`, or writes something other than the element a character reads as,
both ports follow it together, and this section records it.

**Decisions** (each recommended as the first option):
- **D1, the map** (items 1 and 2), with `\n` a `w:br` and `\r` a `w:cr`, as python's:
  - now, with check 55 to confirm it or move `\n` and `\r` in both ports; or
  - after check 55.
- **D2, the refusals** (item 3):
  - refused, as python's, with `InvalidArgument` (a new error class beside `GeneralException`), or Word's own error
    if check 55 shows one. Python's code is `text.not_writable`; each port keeps its own convention; or
  - dropped silently.
- **D3, the guard at save** (item 4):
  - yes; or
  - none, trusting the writers.
- **D4, a bound control's value** (item 5):
  - `textOf`, as before phase 4, until check 55 shows what Word stores; or
  - Office JS's characters, a break mapped to `\n`.
- **D5, a comment's text:**
  - `\r` and `\n` stay paragraph marks there, the form `Comment.content` reads in (`\r` between paragraphs), and
    `insertComment` splits on `\r` too, as `content =` does; or
  - they map as everywhere else.

  Python's `Comment.content =` splits on `\n` now (`_comment_paragraphs`, `docx4j_py/model/content/comments.py`, at
  `b435aad`; read, not run). Whether it splits on `\r` too, once its Phase A reads `\r` between a comment's
  paragraphs, is python's to decide.

**Size:** half a day for check 55, written here and run by Jason. One day for the map, the refusals, the guard and
their tests:
- `content.test.mjs`: every writer and character, untracked and tracked, saved, loaded and read back;
- `customxml.test.mjs`: a bound control holding a break, written back, saved and loaded;
- each refusal leaving the document unchanged;
- the guard on a `w:t` and an attribute set by hand.

No golden moves, since every golden records a read of a well-formed file.

### 60.1 Decisions (2026-10-23)

Jason, 2026-10-23: "D1 to D5 in section 60 seem reasonable". Each is decided as recommended:
- **D1:** the map goes in now, in every text writer, `\n` a `w:br` and `\r` a `w:cr`. Check 55 confirms it, or moves
  `\n` and `\r` in both ports.
- **D2:** U+0002 and the other characters XML 1.0 excludes are refused before anything changes, with `InvalidArgument`
  (a new error class beside `GeneralException`), or Word's own error if check 55 shows one.
- **D3:** the guard at save.
- **D4:** a bound control is written back in `textOf`'s characters until check 55 shows what Word stores.
- **D5:** a comment's `\r` and `\n` stay paragraph marks, and `insertComment` splits on `\r` too.

docx4j-python decided D1, D2 and D4 the same way in its CR-013 (`b435aad`), and keeps lxml's refusal as its D3.

### 60.2 Check 55 written (2026-10-23)

Jason, 2026-10-23: "write check 55". `test/README.md` check 55: 58 cases in one Script Lab run on
`fixtures/check55/build.mjs`'s file:
- `insertText` at the end, `insertParagraph` after, and `insertComment`, each with every character Office JS reads
  (and U+0001, U+0007, U+2011 and U+00AD);
- `comment.content` and tracked `insertText` with a few;
- a bound plain-text control, multi-line and not, whose custom XML node is read back.

Word's save after the run is reopened, to see whether Word reads its own file. `characters.test.mjs` holds the file
and the snippet to each other, and runs the snippet through the Word shim. Run the same day (section 60.3).

### 60.3 Check 55's run (2026-10-23)

Jason ran it the same day (Word 365, 16.0.20326.20232, PC): `test/README.md` check 55, the JSONs in
`test/fixtures/check55/`, Word's save in `test/check55/`. Word refused nothing and threw no error. Its save holds no
character XML 1.0 excludes, and Word reported no problem opening the file or its own save again (Jason).

| Written | `insertText` (tracked: the same, in the `w:ins`) | `insertParagraph` | `insertComment`, `comment.content` |
|---|---|---|---|
| `\t`, U+000B, U+000C, U+000E, U+001E, U+001F | `w:tab`, `w:br`, page break, column break, `w:noBreakHyphen`, `w:softHyphen` | the same | the same |
| `\n`, `\r`, `\r\n` | a new paragraph each, `\r\n` one; tracked, the new mark inserted | the escape as text: a backslash, then `n` or `r` | a new paragraph each, `\r\n` one |
| U+0002, U+0001 | gone from the OOXML (a run boundary where it stood); read in the paragraph's text until the save, not after | the same | gone |
| U+0007 | gone | gone | gone |
| U+2011 | a character, in a run of its own in Cambria Math | the same | the same |
| U+00AD | a character in the `w:t` | the same | the same |

The bound controls (cases 52 to 58) weren't measured: `body.contentControls.getByTag` found none of the seven,
`ItemNotFound`, so nothing was written to them. All seven are plain-text controls. Office JS's `body.contentControls`
may list rich-text controls only; that is not measured, and would explain it.

**Against the decisions (section 60.1):**
- **D1, the map:** confirmed for `\t`, U+000B, U+000C, U+000E, U+001E and U+001F, in every writer measured.
- **D1, `\n` and `\r`:** Word differs. Its `insertText` and its comments make a paragraph of `\n`, of `\r`, and of
  `\r\n` together. D1 said check 55 moves them in both ports if so.
  - `insertParagraph` writes their escapes as text, which keeps neither the character nor a break. That isn't
    worth following.
- **D2, the refusals:** Word refuses none of the three it was given. It drops them: U+0007 at once, U+0002 and
  U+0001 by the save (until then its paragraph text reads them). D2 said Word's own error if check 55 showed one,
  and it shows none.
- **D3, the guard at save:** unaffected; Word's save holds no such character.
- **D4, a bound control's value:** not measured. `textOf` stands, as decided, until a check finds the controls.
- **D5, comments:** confirmed. `\r`, `\n` and `\r\n` (one) make paragraphs through `insertComment` and
  `comment.content`.
- **U+2011 and U+00AD** stay text, as the map has them. Word's Cambria Math run for U+2011 is its font fallback;
  this package sets no font.

**To decide (Jason):**
- **E1, `\n` and `\r` in `insertText`** (and the writers that go through `splice`): a paragraph break each,
  `\r\n` one, as Word's. The returned `Range` spans the paragraphs, as Word's reads `x\ry`. Recommended, as D1
  provides. Tracked, the new mark is marked inserted (`w:pPr/w:rPr/w:ins`), as Word's.
- **E2, `\n` and `\r` in `insertParagraph`** (and `Body.insertParagraph`, `Paragraph.text =`), where Word writes the
  escape as text:
  - a recorded departure: one paragraph, `\n` a `w:br` and `\r` a `w:cr`, as D1 decided (recommended; it keeps the
    one paragraph the call promises, and what the caller wrote reads back); or
  - a paragraph break each, as `insertText`'s; or
  - Word's escape text.
- **E3, U+0002 and the other excluded characters:**
  - dropped, as Word drops them (recommended: an add-in that runs in Word without an error runs here without one,
    and the three measured have no element to become); the guard at save stays behind it; or
  - refused, as D2 decided and docx4j-python decided (`text.not_writable`).
- **E4, a check 55b for the bound controls:** the seven cases again, the controls found through
  `paragraph.contentControls` and through `getContentControls` with the plain-text type, each lookup recorded, to
  measure D4.

E1 and E3 change what docx4j-python decided, so it is to be told, and both ports follow together.

### 60.4 Decisions E1 to E4 (2026-10-23)

Jason, 2026-10-23: "E1 to E4 as recommended". With D1 to D5 (section 60.1), what section 60 implements:
- **E1:** every writer through `Paragraph.splice` makes a paragraph of `\n`, of `\r`, and of `\r\n` together, as
  Word's `insertText` does. That covers `insertText` at any location, `Range.insertText`, `replaceText`, `Replace` across
  paragraphs and a control's `insertText` into its text.
  - Both halves keep the paragraph's properties, and the returned `Range` spans them.
  - Tracked, the new mark is marked inserted.
  - A split inside a hyperlink, a revision or a smart tag cuts it in two. One inside a run-level content control, a
    field, an equation or a kept `mc:AlternateContent` is refused, as `insertParagraph`'s split is (`splitParagraph`,
    CR-014 section 10). Word wasn't measured there.
- **E2:** `insertParagraph` (on `Paragraph`, `Body`, `Range`, a content control, a table, a list) and `Paragraph.text =`
  write one paragraph: `\n` a `w:br`, `\r` a `w:cr`, and `\r\n` one `w:br`, as `insertText`'s `\r\n` is one break.
  - This is a recorded departure from Word, which writes the escapes as text and loses the break.
- **E3:** U+0002 and the other characters XML 1.0 excludes are dropped at the write, with no error, as Word drops the
  three it was given.
  - This supersedes D2.
  - The guard at save (D3) stays behind it.
  - `Paragraph.text = paragraph.text` on a paragraph holding a note reference loses the reference silently; Word has no
    such setter to compare.
- **E4:** check 55b measures the bound controls (section 60.5).
- **D5 with E1:** a comment's `\r\n` is one paragraph mark, as Word's.

docx4j-python decided refusals (`text.not_writable`) and `\n` a `w:br` in every writer. E1 and E3 change that, so it is
told, and both ports follow Word together.

### 60.5 Check 55b written (2026-10-23)

E4's check, `test/README.md` check 55b, on `fixtures/check55/build.mjs`'s second file (`check55bBytes`):
- the seven bound cases again, with a plain character (U+0041) as a baseline for each kind of control;
- each control looked for five ways: `getContentControls` with the plain-text type, on the range and on the body, and
  `contentControls` on the paragraph, the range and the body;
- a case that writes nothing, its node holding a line feed, for what Word shows of one on open.

It measures D4, and whether `body.contentControls` lists plain-text controls in Word. If it doesn't, this package's
`Body.contentControls`, which lists every kind, is a difference to record. `characters.test.mjs` holds the file and the
snippet to each other and runs the snippet through the Word shim. Run the same day (section 60.6).

A data point from docx4j-python's own Word check (its CR-013 section 10.14, `8d477e6`). In Word 365's *repaired* save of
its file 3, a multi-line plain-text control's line break went into its node as `\r\n` (`line one\r\nline two`).
Its write-back writes `\n`, and Word opened its files whose nodes hold `\n`. It is one measurement, from a repaired
file; check 55b's cases 2 to 4 and 10 measure it directly (section 60.6).

### 60.6 Check 55b's run (2026-10-23)

Jason ran it the same day (Word 365, 16.0.20326.20232): `test/README.md` check 55b, the JSON in `test/fixtures/check55/`,
Word's save in `test/check55/`. Word reported no problem opening the file (Jason).

**Which ways find a plain-text control.** `getContentControls({ types: ['PlainText'] })`, on the range and on the body,
found every one. `contentControls` on the paragraph, the range and the body listed none: 0 of the body's 10. So in Word
those collections list rich-text controls, and check 55's `getByTag` was given an empty one. This package's
`contentControls` lists every kind, and it has no `getContentControls`.

**A bound control's writes** (`insertText('x' + c + 'y', 'Replace')`):

| Written | Multi-line: the control | Multi-line: the node | Single-line: the control | Single-line: the node |
|---|---|---|---|---|
| `A` | `xAy` | `xAy` | `xAy` | `xAy` |
| U+000B | `x`, `w:br`, `y` | `x\r\ny` | `xy` | `x\r\ny` |
| `\n`, `\r` | made a block-level control in a paragraph of its own: `x`, `w:br`, `y` | `x\r\ny` | the same, `xy` | `xy` |
| U+001E | `x`, `w:noBreakHyphen`, `y` | `x-y` | | |
| U+0002 | `x`, `y` (its text read U+0002 until the save) | `x y` | | |

**Reading a node** (case 10): `line1`, a line feed and `line2` showed as `line1`, a `w:br` and `line2`, as
`runsForValue` (docx4j's) writes it here. Word's XML of the node read `line1\r\nline2` from then on, in the session and in
its save. Word's save writes the `\r\n` as raw bytes. A conforming XML parser reads raw CR LF in text as a line feed
(XML 1.0 section 2.11), so a reader of Word's file other than Word sees `\n`.

**Against the decisions:**
- **D4** (a bound control written back in `textOf`'s characters, a break `\n` and the hyphens U+2011 and U+00AD): Word
  writes a break as `\r\n` and a non-breaking hyphen as `-`. A soft hyphen wasn't measured.
- **E1**'s refusal of a split inside a run-level content control: Word, given `\n` or `\r` there, moved a bound
  plain-text control to block level, in a paragraph of its own.
- **E3:** U+0002 never reaches a node here, since it is dropped at the write. Word puts a space in the node.

**To decide (Jason):**
- **F1, a break in a node:**
  - `\n`, as D4 has it and docx4j-python writes it ("docx4j's character", its note). Recommended: a conforming parser
    reads Word's raw `\r\n` as `\n`, this package's parser too, and Word reads a node's `\n` as a break (case 10). So
    the two differ only in the bytes; or
  - `\r\n`, Word's bytes. This package's serializer writes a CR raw in Node; a browser's isn't measured.
- **F2, a non-breaking hyphen in a node:**
  - `-`, as Word writes it (recommended: the node holds what a reader of Word's own file reads); or
  - U+2011, `textOf`'s, as D4.
- **F3, a line break into a single-line plain-text control:** dropped from the control, as Word does, with the node
  following the control (`xy`), not Word's `x\r\ny`. Recommended: Word's node contradicts its own control.
- **F4, `\n` or `\r` into a run-level content control:**
  - refused, as E1 has it (recommended; what Word does was measured for a bound plain-text control alone, and moves the
    control); or
  - Word's: the control made block-level in a paragraph of its own.
- **G1, `contentControls`:**
  - a recorded departure: it keeps listing every kind, and `getContentControls({ types })` (WordApi 1.5) is added,
    filtering by type as Word's does (recommended: listing rich-text controls alone would silently empty every caller's
    list of plain-text, date, drop-down and check-box controls); or
  - follow Word: `contentControls` lists rich-text controls only.

F1 and F2 matter to docx4j-python, which writes `\n` and U+2011 (`text_of`'s characters, D4's), so it is told.

### 60.7 Decisions F1 to F4 and G1 (2026-10-23)

Jason, 2026-10-23: "decisions F1 to F4, G1 all make sense". Each is decided as recommended:
- **F1:** a bound control's line break goes to its node as `\n`, as D4 has it.
- **F2:** a non-breaking hyphen goes to the node as `-`, as Word writes it. That changes D4's U+2011. A soft hyphen stays
  D4's U+00AD, unmeasured.
- **F3:** a line break written into a single-line plain-text control is dropped, as Word drops it, and the node follows
  the control.
- **F4:** `\n` or `\r` written into a run-level content control is refused, as E1 has it. Word moves a bound
  plain-text control to block level there, and that is recorded, not followed.
- **G1:** `contentControls` keeps listing every kind, a recorded departure from Word, whose collections list rich-text
  controls alone. `getContentControls({ types })` (Office JS, WordApi 1.5) is added, filtering by type as Word's does,
  and `test/office-js-subset.ts` declares it.

With D1 to D5 and E1 to E4, section 60 is decided and ready to implement. docx4j-python is told of F1 and F2, which
change what it writes, and of E1 and E3.


### 60.8 Implemented (2026-10-23)

Jason, 2026-10-23: "implement Sections 60 and 61". Every decision is built as sections 60.1, 60.4 and 60.7 record it.
- **The map** (`officeText.mts`): `officeItems` writes each character that is an element as it (tab, U+000B, U+000C,
  U+000E, U+000D, U+001E, U+001F), and `dropExcluded` drops what XML 1.0 excludes (E3). `forWriter` turns a line feed and
  a carriage return into what each kind of writer makes of them.
- **`Paragraph.splice`** (every `insertText`, `Range.insertText`, `replaceText`) inserts the text as before
  (`spliceText`), then writes the inserted span's characters as their elements, each in its run (`writeElements`). So
  every path, tracked or not, beside a revision or inside one, takes the map, and no offset moves.
  - A line feed or carriage return is a paragraph break (E1): the lines' text is inserted, then the paragraph is split
    after each line (`breakParagraphAt`, over `splitParagraph`). The returned `Range` spans the paragraphs, and a range
    the text went before or in place of moves with it (`Range.cover`).
  - Before anything changes, a break is refused where the text lands in a field, an equation, a kept
    `mc:AlternateContent` (`assertBreakable`) or a run-level content control (F4, `textForRunControl`).
  - A plain-text control (`w:text`) takes a break as its kind does: a `w:br` in a multi-line one, nothing in a
    single-line one (F3), as does a bound block control (section 61 item 3).
- **One paragraph** (E2, `oneParagraphRun`): `Paragraph.text =`, `insertParagraph` on a paragraph, a body (and so a
  cell's `value`, a table's `values`, a list), a range (`insertParagraphAt`) and a block control, write `\n` and `\r\n`
  as a `w:br` and `\r` as a `w:cr`.
- **Comments** (D5): `insertComment` splits at `\r`, `\n` and `\r\n` as `content =` does, and each line's run takes the
  map.
- **The guard at save** (D3, `assertXmlCharacters`): `XmlPart` and `DefaultXmlPart` refuse to give bytes holding a
  character XML 1.0 excludes, naming the part, the code point and where. A save's error, docx4j's "Problem saving
  part", has it as its cause.
- **A bound control written back** (D4, F1, F2; `boundValueOf`): `textOf`'s characters, a non-breaking hyphen `-`.
- **`getContentControls(options?)`** (G1) on `Body`, `Paragraph`, `Range` and `ContentControl`, filtering
  `contentControls` by `types`, and declared in `test/office-js-subset.ts`.

**Found and fixed on the way.** Text put into a paragraph whose every run is hidden took the first run's properties,
its hidden style with them: the text was hidden too, so it read as nothing, its returned range was wrong, and its
characters escaped the map (the save guard caught it). With no visible run beside it, new text now takes no hidden run's
look (`visibleFirstRunRPr`). This was so before section 60, silently.

**Fixed after `6285dfa`**, found comparing docx4j-python's port the same day. A break at a paragraph's end added an
empty paragraph after it, so the last paragraph of a section kept the section break and the new one fell into the next
section. It now splits as a paragraph mark does (`splitAtEnd`): what the paragraph held goes into a new paragraph in
front of it, and the original keeps its mark, its section break and its paraId, empty. That is docx4j-python's rule
too, and the same as a split inside the text.

**Held by:**
- `characters.test.mjs`:
  - check 55's snippet run through the Word shim, held to Word 365's run case for case. 42 cases agree; the rest are
    E2's departure (3 cases) and E3's (6, held to Word's reopened report instead, since Word drops the characters at its
    save).
  - check 55b's the same way (after `applyBindings`, standing in for Word's open). The differences are F4's refusal
    (3 cases) and E3's (1). The nodes as F1 and F2 write them.
  - each writer and each rule: the map, E1 (untracked, tracked and across paragraphs, the range), the refusals, E2,
    D5, F3, the guard, G1, and the hidden-run case.
- Two sweeps over the 825 `.docx` of this repository, docx4j's test resources and the editor:
  - every part unmarshalled and saved: the guard refuses none;
  - a line break and a line feed written into the first twelve paragraphs of each, untracked and tracked (12,454
    writes): every file saves and loads again, and every range reads what was written. The refusals are F4 (136), E1's
    unsplittable places (114) and a kept branch's read-only paragraphs (58).


### 60.9 `dropExcluded` and `officeItems` exported, for the editor (2026-11-09)

**Asked by** the editor (its UPSTREAM-25, ED-008 section 8.8, install item 18). The editor applies the writers' rule for the characters XML 1.0 excludes to text that reaches its own layer without going through a writer here, and carried a copy of the two functions, held to these by test. Jason, 2026-11-09: "UPSTREAM-25: export dropExcluded and officeItems in 0.7.0".

**Exported** from `model/content/index.mts`, and so from `.` and `./model`, unchanged, as CR-014 section 15 exported the matchers: `dropExcluded(text)`, the text without the characters XML 1.0 excludes (E3), and `officeItems(text)`, a run's items for a text, each character a writer writes as an element given as that element and the rest as `w:t` (D1). Neither takes a line feed's meaning, which is the writer's (E1, E2, F3).

**Tests.** `readers.test.mjs` checks that both entry points export them, each on a text holding every kind, and `dropExcluded` against `insertText`. `test/nodenext/consumer.mts` uses both by the package's name.
## 61. A bound block control of plain text holds one paragraph (proposed and decided 2026-10-23)

*From docx4j-python's Word check of its CR-013 phase A (its section 10.10, `88601a6`), sent at Jason's request on
2026-10-23, and confirmed here at `1e61bb1`. Written at Jason's word, 2026-10-23 ("write CR-002 section 61 for the
two-paragraph bound control that Word can't open"); D1 to D4 decided the same day as recommended (section 61.1). Nothing
implemented.*

**What Word does** (docx4j-python's check, Word 365). Its file 3 held two block-level controls bound to one custom XML
part:
- a multi-line plain-text control (`w:text w:multiLine`) holding `line one`, a `w:br` and `line two`, its node
  `line one\nline two`;
- a control with no type element, given a second paragraph by `insert_paragraph(location="End")`, its node then
  written back as `Note\nsecond paragraph`.

Word couldn't open it and repaired it. The repair added `<w:text/>` to the second control, making it plain text,
joined its paragraphs (`Notesecond paragraph`), and wrote its node as `Note\r\nsecond paragraph`. Of four variants,
each undoing one change (Jason: "3a unreadable; others 3b 3c 3d open fine"):

| Variant | The untyped control | Its node | Word |
|---|---|---|---|
| 3a | two paragraphs | `Note` | can't open it |
| 3b | one paragraph | `Note\nsecond paragraph` | opens |
| 3c | as it was (only the plain-text control changed) | | opens |
| 3d | two paragraphs, its `w:dataBinding` removed | | opens |

So the trigger is a bound block control with no type holding two or more paragraphs; neither the node's line feed
nor the multi-line control is. Not measured: a `w:text` block control with two paragraphs, and a `w:richText` one.

Check 55b (section 60.6) agrees from the other side: Word's own writes keep a bound plain-text control to one
paragraph. A `\n` or `\r` written into one became a `w:br` inside it, even as Word moved the control to block level.

**What this package does** (measured at `1e61bb1`, a probe):
- A bound block control with no type element reads as `RichText`. `insertParagraph('second paragraph', 'End')` on it
  isn't refused, and the save keeps both paragraphs: docx4j-python's file 3a, in this package's markup. Word hasn't
  opened this package's file.
- `updateFromContentControls` writes `Note\rsecond paragraph` into its node: `ContentControl.text`'s `\r`, which D4
  turns into `textOf`'s `\n` once section 60 is implemented.
- Every write that adds a block goes through one of two places:
  - `Body.insertElement`: `insertParagraph` on a body, a paragraph, a control or a range, `insertTable`, `insertXml`
    and `insertOoxml`;
  - `splitParagraph` (`spanEdits.mts`): `Range.insertParagraph` inside a paragraph, and E1's `insertText` with `\n`
    once section 60 is implemented.

**Elsewhere.** docx4j's `UpdateXmlFromDocumentSurface` (at `30fb41024`) treats a bound control with no type as plain
text, docx4j-python's note says, and writes flat OPC only for `w:richText` or `od:progid=Word.Document`. docx4j-python
is drafting, as its CR-014 phase 1, a refusal before anything changes of any write that would give such a control a
second block.

**Proposal.**
1. **The controls:** a block-level control with a `w:dataBinding` whose content is plain text. That means a `w:text`
   element, or no type element at all, as Word's repair and docx4j's write-back read it. Not a `w:richText` control,
   nor one whose node holds flat OPC: those are Word's rich-text bindings, and hold blocks.
2. **Refused before anything changes:** a write that would leave such a control holding anything but one paragraph.
   That is a second paragraph (an `insertParagraph` into it or beside a paragraph in it, a split), a table, a
   block-level control, or the blocks of `insertXml` or `insertOoxml`. The guard goes in `Body.insertElement` and
   `splitParagraph`, the two places blocks are added.
3. **Text inside one** (with section 60): a `\n` or `\r` in `insertText` becomes a `w:br` in a multi-line control,
   as Word wrote it in check 55b, and is dropped in a single-line one (F3). E1's paragraph doesn't apply there.
   Check 55b measured a run-level control; a block-level one is check 56's.
4. **A file read as it is:** a control already holding two paragraphs is read and saved unchanged, as section 55's D4
   decided for cells. Only a write adding a block is refused; one removing a block isn't. Its write-back joins its
   paragraphs with `\n` (F1).

**Check 56, before the refusal's error is chosen.** Two kinds of file, since a file Word can't open can't run a
snippet:
- **to open only:** this package's own file 3a (a bound untyped block control with two paragraphs), and the same with
  `w:text`, and with `w:richText`. Does Word open each, or repair it?
- **one file with a snippet:** bound block controls, untyped, `w:text` (multi-line and not) and `w:richText`, each
  given Office JS's `insertParagraph('x', 'End')`, `insertTable`, `insertText('x\ny', 'End')` and
  `insertOoxml` of two paragraphs. What Word writes, or the error it throws.

**Decisions** (each recommended as the first option):
- **D1, the controls:**
  - plain text, bound and block-level: `w:text`, or no type element; or
  - only the measured trigger, no type element.
- **D2, refuse or repair:**
  - refused, before anything changes; or
  - repaired as Word repairs, the paragraphs joined into one. Word's repair drops the paragraph break, and a caller
    wouldn't know.
- **D3, the error:**
  - Word's own, as check 56 shows it; `NotSupportedError` where Word does something else; or
  - `NotSupportedError` now, without check 56.
- **D4, a file read as it is:** unchanged, no repair on load or on save.

**Size:** half a day for check 56, written here and run by Jason; half a day for the guard and its tests
(`content.test.mjs`: each block-adding write refused on each kind of control, a removal allowed, the file read as it
is; `customxml.test.mjs`: the write-back of a control already holding two paragraphs). No golden moves.

### 61.1 Decisions (2026-10-23)

Jason, 2026-10-23: "D1 to D6 make sense; record then commit CR-002 section 61". The section has four decisions; each
is decided as recommended:
- **D1:** the rule covers bound block-level controls of plain text: a `w:text` element, or no type element.
- **D2:** a write that would give one a second block is refused, before anything changes. It isn't repaired.
- **D3:** the error is Word's own, as check 56 shows it, and `NotSupportedError` where Word does something else.
- **D4:** a file already holding such a control is read and saved unchanged.

Next: check 56, then the guard.

### 61.2 Check 56 written (2026-10-23)

Jason, 2026-10-23: "write check 56". `test/README.md` check 56, from `fixtures/check56/build.mjs`:
- **Four files only to open**, each one bound block control given a second block by this package's own writers:
  - untyped, two paragraphs (docx4j-python's 3a, in this package's markup);
  - `w:text` multi-line, two paragraphs;
  - `w:richText`, two paragraphs;
  - untyped, a table before its paragraph, so that the control still ends with one.

  A file Word repairs is saved, to read the repair.
- **A file for a snippet:** 16 cases, four kinds of bound block control (untyped, `w:text` multi-line, `w:text`,
  `w:richText`), each given each of Office JS's block writes at its end: `insertParagraph`, `insertTable`,
  `insertText('x\ny')` and `insertOoxml` of two paragraphs. Each control is found as check 55b found them, each way
  recorded. Word's save after the run is opened again.

It answers D3 (Word's own error, if Word refuses) and whether D1's `w:text` and a table belong to the rule.
`bound-controls.test.mjs` holds the snippet's file and the snippet to each other, runs the snippet through the Word
shim, and checks that the four files hold their shapes. Run the same day (section 61.3).

### 61.3 Check 56's run (2026-10-23)

Jason ran it the same day (Word 365, 16.0.20326.20232): `test/README.md` check 56, the JSON in `test/fixtures/check56/`,
Word's saves and repairs in `test/check56/`.

**The four files to open were all unreadable**, and the repairs were all alike:

| File | The control | Word's repair |
|---|---|---|
| 56a | no type element, two paragraphs | `<w:text/>`, one paragraph `start1` |
| 56b | `w:text` multi-line, two paragraphs | `w:text` multi-line kept, one paragraph `start1` |
| 56c | `w:richText`, two paragraphs | `<w:text/>` in place of `w:richText`, one paragraph `start1` |
| 56d | no type element, a table and a paragraph | `<w:text/>`, one paragraph `start1` |

Each repair refilled the control from its node, which held `start1`; the second paragraph, or the table, was lost.
docx4j-python's repair read `Notesecond paragraph` because its node held that text. So D1's rule is too narrow: a
`w:richText` control and a table fail too.

**Word reads every bound block control as plain text.** Opening `56-writes.docx` without a problem, Word gave the
untyped and `w:richText` controls `<w:text/>`, and every lookup reported `PlainText`. Found by `getContentControls()`
with no types and by `parentContentControlOrNullObject`; not by `getContentControls` with `RichText`, nor by
`contentControls`. Not measured: a control whose node holds flat OPC, Word's own rich-text binding.

**Office JS's block writes** (each kind, at the control's end):

| Write | A single-line control (untyped, `w:text`, `w:richText`) | The multi-line control |
|---|---|---|
| `insertTable` | `InvalidArgument`, nothing changed | the same |
| `insertOoxml` of two paragraphs | `GeneralException`, nothing changed | the same |
| `insertParagraph('NEWPARA<n>', 'End')` | the text joins its paragraph (`start1NEWPARA1`); its node `start1\r\nNEWPARA1` | a second paragraph in the control; its node `start5\r\nNEWPARA5` |
| `insertText('x\ny', 'End')` | the line feed dropped (`start3xy`), its node the same | a `w:br` (`start7x`, `w:br`, `y`); its node `start7x\r\ny` |

**Word's own save of that was unreadable to Word** (step 9). Its repair kept `document.xml` byte for byte; only the
revision count, dates, rsids and paragraph ids changed. Case 5's second paragraph, which Word's own `insertParagraph`
wrote, is the likely cause, being 56b's shape. The save also holds single-line controls whose nodes hold `\r\n`, which
this run doesn't separate from it.

**Against the decisions:**
- **D1:** too narrow. Every bound block control fails with a second block, `w:richText` too.
- **D2 (refuse):** confirmed. Word's repair loses content, and its own `insertParagraph` writes a file it can't open.
- **D3 (Word's errors):** `insertTable` refuses with `InvalidArgument`, `insertOoxml` with `GeneralException`.
  `insertParagraph` doesn't refuse.
- **Section 61's item 3** (text inside one): confirmed for block-level controls. A line feed becomes a `w:br` in a
  multi-line control and goes in a single-line one.

**To decide (Jason):**
- **H1, the controls:**
  - every bound block-level control, untyped, `w:text` or `w:richText`, save one whose node holds flat OPC (not
    measured; left as it is); recommended, as Word reads them all as plain text; or
  - D1's plain-text kinds alone.
- **H2, `insertParagraph` into one:**
  - Word's where Word's file is readable: in a single-line control the text joins its paragraph, the node following
    the control (F3). In a multi-line one it is refused, `NotSupportedError`, since Word's own second paragraph makes
    a file Word can't open. Recommended; or
  - refused in every kind; or
  - a `w:br` and the text in a multi-line one, as `insertText`'s line feed is written.
- **H3, the errors:**
  - Word's codes where measured, D3 applied (recommended): `insertTable` refuses with `InvalidArgument`, and
    `insertOoxml` (this package's `insertXml` with it) with `GeneralException`. A write Word wasn't given (a split, a
    table through `insertOoxml`) refuses with `NotSupportedError`; or
  - `NotSupportedError` for all.
- **H4, the type a reader reports:**
  - `PlainText` for a bound block control with no type element or `w:richText` (its node not flat OPC), single-line,
    as Office JS reports it; the file is left as it is (D4). Recommended; or
  - as now, `RichText`.

### 61.4 Decisions H1 to H4 (2026-10-23)

Jason, 2026-10-23: "recommendations H1 to H4 are ok". With D1 to D4 (section 61.1), what section 61 implements:
- **H1:** the rule covers every bound block-level control, whether untyped, `w:text` or `w:richText`. A control whose
  node holds flat OPC is left as it is (not measured). This supersedes D1.
- **H2:** `insertParagraph` into one follows Word where Word's file is readable. In a single-line control the text
  joins its paragraph, and the node follows the control (F3). In a multi-line control it is refused with
  `NotSupportedError`, since Word's own second paragraph there makes a file Word can't open.
- **H3:** the errors are Word's codes where measured: `insertTable` refuses with `InvalidArgument`, and `insertOoxml`
  (and this package's `insertXml` with it) with `GeneralException`. A block write Word wasn't given refuses with
  `NotSupportedError`.
- **H4:** a reader reports a bound block control with no type element or `w:richText` (its node not flat OPC) as
  `PlainText`, single-line, as Office JS does. The file is left as it is (D4).

Section 61 is decided and ready to implement, with section 60.

### 61.5 Implemented (2026-10-23)

With section 60, as sections 61.1 and 61.4 decide it.
- **The rule's controls** (H1, `isBoundBlockControl`): a block-level control with `w:dataBinding`, untyped, `w:text`
  or `w:richText`, whose node doesn't hold flat OPC. A node not resolved (the custom XML parts not loaded) counts as
  not flat OPC. `w15:dataBinding` is Word's rich-text binding and isn't covered.
- **The guard** (D2, H3; `assertControlHolds`), before anything changes, where blocks are added:
  - `Body.insertElement`: `insertParagraph` beside a paragraph in one, `insertTable` (`InvalidArgument`),
    `insertXml` and `insertOoxml`, a `Replace` checked before the body is cleared (`GeneralException`);
  - `splitParagraph`, a range's `insertParagraph` inside one;
  - a control made around its paragraph (`Paragraph.insertContentControl`, a range's across paragraphs), checked before
    the paragraph is taken into the new control.

  Elsewhere the error is `NotSupportedError`. `InvalidArgument` is new beside `GeneralException`.
- **`ContentControl.insertParagraph('Start' | 'End')`** (H2): into a single-line control the text joins its paragraph
  and the node follows; into a multi-line one, refused.
- **The text inside one** (item 3): a line break is a `w:br` in a multi-line control and goes in a single-line one.
- **The reported type** (H4): `ContentControl.type` is `PlainText` for a bound block control with no type element or
  `w:richText`. `isMultiLine` stays false for those. The binding passes now bind an explicit `w:richText` control under
  `w:dataBinding` as text, both ways, since Word reads it as plain text, where they skipped it.
- **A file read as it is** (D4): a control already holding two paragraphs loads and saves unchanged, a block can be
  removed from it, and its write-back joins its paragraphs with `\n`.

**Held by** `bound-controls.test.mjs`:
- check 56's snippet through the shim, held to Word's run case for case, but for H2's refusal and the two writes the
  shim's `ContentControl` hasn't (`insertTable`, `insertOoxml`);
- every block write refused on each kind, with Word's codes and nothing changed;
- H2, item 3 and H4 on each kind, the file saved and opened again;
- what the rule leaves alone: an unbound control, a `w15:dataBinding` one, and a file holding two paragraphs.

Check 56's four files to open are written as text since, this package's writers no longer making them.

### 61.6 From docx4j-python's review: binding over more than one block (2026-10-23)

*docx4j-python's consistency review of its port against this package (items C2 and C3). Jason, 2026-10-23: "do 1 now,
and 2 and 3 with it".*
- **`applyBindings`** over a control the rule covers (H1) that already holds more than one block now writes one
  paragraph: the value goes into its first paragraph, and every other block goes (`setBoundContent`, `removeBlocks`:
  the relationships only they used, and the comments whose references they held, go on save). That is what docx4j's
  `bind.xslt` writes. Before, only the first paragraph took the value, so a control holding two kept them, and Word
  couldn't open the file. A control holding a table is still a container to the binding pass, as to docx4j's, and is
  left as it is. A cell or row control, and a block control the rule doesn't cover (`w15:dataBinding`, Word's
  rich-text binding), keep the old behaviour. *Since section 73 they are cut to one paragraph too, a row left alone.*
- **`setMapping` and `setMappingByNode`** refuse, before anything changes, to write `w:dataBinding` on a block control
  that holds more than one paragraph (`NotSupportedError`): a plain-text one, `w:text` or one already bound by
  `w:dataBinding`. An unbound untyped or `w:richText` control gets `w15:dataBinding`, Word's rich-text binding, and may
  hold blocks.

**Held by** `bound-controls.test.mjs`: binding over docx4j-python's 3a and 56c writes one paragraph, and the file opens
again; the refused mapping changes nothing, a one-paragraph control then binds, and an untyped control takes `w15`. A
sweep of `applyBindings` over the 96 documents with bound controls, against `6285dfa`, moves only check 56's Word saves,
whose case 5 holds two paragraphs.

### 61.7 At run level (recorded 2026-11-02, CR-020 section 8.1)

Check 73b (CR-020) measured H4 at run level: Word's Office JS reports `PlainText` for `bind-plain.docx`'s B8, a run-level
control with no kind bound by `w:dataBinding`, in every run. Here it reads `RichText`, since the rule (`isBoundBlockControl`)
covers block controls only. Not changed; `store-items.test.mjs` lists the difference.

Docx4j CR-072's phase 0 probe (`bind-rich-explicit.docx`, Word 365's save on the share's `bind-fun/`, 2026-11-02; CR-012
section 27) measured the bind at run level too: Word binds RX1, a run-level control with an explicit `w:richText` and a
`w:dataBinding`, showing its node's value on an ordinary open and saving `w:text` in place of `w:richText`, as it does a
block-level one (RX2). `applyBindings` here leaves RX1 (`applyBindingTo`'s deferral of explicit rich text, which section 61
lifted for block controls only), and binds RX2 and the run-level untyped RX3 as Word does. So at run level, as at block
level, Word reads a control bound by `w:dataBinding` as plain text, untyped or `w:richText`: its type (B8) and its bind
(RX1). Not changed; for Jason, with the run-level `PlainText` type: section 61's H4 at run level, the type and the bind
(no paragraph rule there, a run-level control holding no blocks).

## 62. A paragraph break inside a field's result, and a tracked delete of an equation (proposed and implemented 2026-10-23)

*From docx4j-python's consistency review of its port against this package (items B2 and B11), where the two ports
differ and neither has measured Word. Jason, 2026-10-23: "tell me more about B2 and B11. do we know what word does?";
then "write check 57". Nothing was decided or implemented then; section 62.3 has the decisions and the fixes.*

**B2, a paragraph break inside a field's result.** `insertText` with a `\n` or `\r` makes a paragraph break (section
60, E1), and `Range.insertParagraph` splits a paragraph at the range (CR-014 section 12). Where the split falls
inside a field:
- **this package** refuses it inside a `w:fldSimple`, which is one element in one paragraph and can't be cut in two
  (`assertBreakable` and `splitParagraph`, `SPLITTABLE`). Inside a complex field's result it splits: the field's
  begin and separator stay in the first paragraph, its end goes to the next, so the field runs across them;
- **docx4j-python** refuses both.

What is known: a complex field across paragraphs is a form Word writes. `loadAndSave.docx`, saved by Word, holds a
table of contents whose field runs across three paragraphs, and the text model reads fields open across blocks
(`Extractor.fieldsAtBlocks`). What isn't: what Word's `insertText` and `insertParagraph` do inside a field's result.
An update of the field replaces its result either way.

**B11, a tracked delete of a paragraph holding an equation.** This package is of two minds:
- `Range.delete` of a range taking an equation, under tracking, is refused (`assertPlaceable`, CR-012 phase 4): a
  tracked change inside an equation is its math runs' own, which nothing here writes;
- `Paragraph.delete` of the paragraph holding it goes ahead (`trackedDelete`, through `deleteText` with `WHOLE`). It
  wraps the paragraph's runs and the `m:oMath` or `m:oMathPara` in one `w:del` and deletes the mark. The schema allows
  it (a `w:del` holds run-level content, `m:oMath` and `m:oMathPara` among it). Measured at `f544b8f` on section 51's
  `equations-accept-all.docx`: the listing gives one change whose text is the runs' and the mark's, without the
  equation's, and Accept All takes the paragraph and its equation (28 paragraphs to 27).

docx4j-python refuses both. Word's own form for deleted equation text, from section 51's Word file, is a `w:del`
inside each `m:r` and one in each structure's `m:ctrlPr`, not one around the equation. Whether Word reads the outer
form as a deletion, or accepts and rejects it, isn't known: no file in the corpus holds one (section 51's U7).

**Recommendation, before check 57:** B2 as this package has it; B11 refused in `Paragraph.delete` as in
`Range.delete`, until Word's form is measured and written. Check 57 measures both.

### 62.1 Check 57 written (2026-10-23)

Jason, 2026-10-23: "write check 57". `test/README.md` check 57, from `fixtures/check57/build.mjs`: one file, a region
per case, ten cases.

| Case | What the snippet does | On |
|---|---|---|
| 1, 2 | `insertText('x\ny', 'After')` on the word `FA<n>` in the field's result, untracked | a complex `QUOTE` field; a `w:fldSimple` |
| 3, 4 | `insertParagraph('NEWPARA<n>', 'After')` on the same word | the same two |
| 5, 6 | nothing: the file holds what this package's tracked `Paragraph.delete` writes today | a display equation (`m:oMathPara`); an inline one with words either side |
| 7, 8 | `paragraph.delete()` under `TrackAll` | the same two |
| 9, 10 | under `TrackAll`, the paragraph's `Content` range deleted; the range from `L10` to `R10`, the equation inside it | the same two |

Each region is reported after its write: its text, paragraphs, OOXML, tracked changes (`getTrackedChanges`) and
fields (`fields`, with each one's code and result). Word's save after the run is accepted and, separately, rejected,
each saved. The questions: does Word split a field's result, refuse, or put the break elsewhere, and is the field then
one field? Does Word show cases 5 and 6 as deleted, and do Accept All and Reject All take or keep their equations?
What markup does Word write for cases 7 to 10, and how does it accept and reject it?

`fields-equations.test.mjs` holds the snippet's file and the snippet to each other, checks that cases 5 and 6 hold
what `Paragraph.delete` writes for their shapes, and runs the snippet through the Word shim: cases 1 and 3 split the
complex field, 2 and 4 are refused, 7 and 8 delete as 5 and 6 hold, 9 and 10 are refused, and the shim has no `fields`.

### 62.2 Check 57 run (2026-10-23)

Jason ran check 57 on Word 365 (16.0.20326.20232, PC) the same day, in All Markup. Word opened the file without a
problem and showed regions 5 and 6 as deleted: the display equation struck through in the revision colour, and the
inline one with the words either side of it (his screenshot). The JSON is
`test/fixtures/check57/57-fields-equations-word365-run.json`. Word's saves are in `test/check57/` with a SHA-1
manifest: after the run, after Accept All, and after Reject All.

**B2, a complex field (cases 1 and 3).** Word did what this package does:
- `insertText('x\ny', 'After')` split the field's result after `FA1x`. The begin, instruction and separator stayed in
  the first paragraph, and the end went with `y FB1` to the next.
- `insertParagraph` put `NEWPARA3` between the two halves.
- Word's `fields` lists one field in each region, its result running across the paragraphs (`FA1x\ry FB1`,
  `FA3\rNEWPARA3\r FB3`).
- The paragraphs, the text and the OOXML match this package's, region for region. Word's save keeps `FA1` and `x` as
  two runs, where its OOXML read shows one.

**B2, a `w:fldSimple` (cases 2 and 4).** Word didn't refuse. It rewrote the field as a complex field (begin, a
`w:instrText` holding the `w:instr`, separator, the result's runs, end) and split it as in cases 1 and 3. The regions
match cases 1 and 3's word for word. This package refuses. The check didn't leave any `w:fldSimple` untouched, so it
doesn't show whether Word's save also rewrites one that nothing edited.

**B11, this package's form (cases 5 and 6).** Word reads the single `w:del` around an equation as its own form.
- Its OOXML read and its save write cases 5 and 6 exactly as cases 7 and 8, apart from the author and date: a `w:del`
  inside each `m:r` and in the `m:sSup`'s `m:ctrlPr`, the runs outside the equation each in a `w:del`, and the mark
  deleted.
- Each region lists one deletion, which includes the equation's text.
- Accept All took each paragraph, equation and all, and Reject All gave back the source paragraphs.

**B11, Word's `paragraph.delete()` (cases 7 and 8).** Under `TrackAll` Word wrote that same form. Each region lists
one change; Accept All took the paragraphs and Reject All restored them.

**B11, a range delete (cases 9 and 10).** Word went ahead in the same form and kept the paragraph mark.
- Case 9's `Content` range kept the paragraph, which Accept All left empty (`<w:p/>`).
- Case 10 deleted `L10 `, the equation and ` R10` as one change, and Accept All left `keep10a  keep10b`.
- This package refuses both (`assertPlaceable`, CR-012 phase 4).

**This package against Word's saves** (`fields-equations.test.mjs`):
- **Reject All** of Word's save after the run matches Word's Reject All, region for region, once adjacent runs with
  the same properties are joined (Word's save joins them).
- **Accept All** matches Word's, except in the six regions where a whole equation was deleted in Word's form (F1).
  - Word also removes the emptied `m:oMath` and its `m:oMathPara`, and the paragraph goes when its mark was deleted.
  - Here `mathRun` removes each `m:r` and `mathStructure` removes the `m:sSup` (section 51), but the empty `m:oMath`
    stays. Where the mark was deleted, it joins the next paragraph:
    `<w:p><m:oMathPara><m:oMath/></m:oMathPara><w:r><w:t>END5</w:t></w:r></w:p>`.
  - docx4j's `Resolver.mathRun` does the same (`VERSION_17_3_5`). Section 51's file never deleted a whole equation.
  - Neither does any fixture: no Accept All or Reject All of the 22 resolutions over fixtures holding equations leaves
    an empty `m:oMath`. Fixing F1 moves no golden.
- **`Paragraph.text`** reads an untracked equation as Word does (`𝐸=𝑚,𝑐-2.`): the Reject All save, read here, matches
  the run's All Markup text. The defect (F2) is in Word's form of a deleted equation.
  - Under Simple Markup's rule (deleted text left out, CR-012 phase 4), it reads the `m:sSup`'s own characters,
    `,-.`, although its `m:ctrlPr` holds a `w:del`.
  - This package's form of the same deletion reads `''`.
  - Word's Simple Markup reading wasn't measured, but two forms that Word reads as one read differently here.
- **The listing** gives one change per case, as Word's does. Its text comes from docx4j's reader: `E=mc2` in Word's
  form, and none of the equation's text in this package's own form.

**To decide:**
- **D1, a paragraph break inside a `w:fldSimple`.** Recommended: do as Word does in `insertText` and `insertParagraph`
  alike. Rewrite the `w:fldSimple` as a complex field, then split it:
  - its `w:instr` becomes a `w:instrText`;
  - its `w:fldLock` and `w:dirty` go on the begin `w:fldChar`, with its `w:fldData` inside it.
  The other way is to keep the refusal.
- **D2, B11.** Word reads `Paragraph.delete`'s form as its own, so that form stays and section 62's recommended
  refusal is withdrawn. A tracked range delete that takes an equation whole (cases 9 and 10) is what Word does.
  - Recommended: allow it, writing Word's form (a `w:del` in each `m:r` and in each structure's `m:ctrlPr`). Write
    that form in `Paragraph.delete` too, so that this package's saves match Word's region for region. F2 has to be
    fixed first, since the readers would then meet Word's form in this package's own output.
  - The smaller way: allow it, writing the single-`w:del` form. Word read that form as its own only with the mark
    deleted (cases 5 and 6).
  - Either way, a range that starts or ends inside an equation stays refused, since it isn't measured.
- **F1 and F2** are defects in how Word's form is read and resolved, whatever D2 decides: Word's own files hold that
  form. F1 is docx4j's defect too, so the fix also belongs in docx4j's `Resolver.mathRun` (a note to docx4j-25).
  Recommended: fix both here, and F1 in docx4j as well.

`fields-equations.test.mjs` holds the run as it stands, so a decision announces itself by failing it:
- Word's JSON and saves (the manifest);
- the shim's run against Word's, case for case;
- Word's save after the run, accepted and rejected here, against Word's own Accept All and Reject All, with F1's six
  regions listed;
- the readers on Word's saves, with F2 listed.

### 62.3 D1 and D2 decided, F1 and F2 fixed (2026-10-23)

Jason, 2026-10-23: "D1 agreed; D2 agreed; fix F1 and F2". All four are implemented, held to Word 365's check 57 by
`fields-equations.test.mjs`.

**D1, a paragraph break inside a `w:fldSimple`.** It is split as a complex field's result is split, after the field
is made a complex field as Word made it (`spanEdits.mts`, `unfoldSimpleFieldsAround`, from `splitParagraph`, so
`insertText` with a line break and `insertParagraph` alike):
- a run holding the begin `w:fldChar`, carrying the field's `w:fldLock`, `w:dirty` and `w:fldData`;
- a run holding the `w:instr` as a `w:instrText`;
- a run holding the separator, then the field's content;
- a run holding the end.

Each `w:fldSimple` around the split is unfolded, the innermost first. The check before anything changes now accepts a
`w:fldSimple` (`BREAKABLE`: `SPLITTABLE` and the simple field). Cases 2 and 4 through the shim now match Word's run.

Not measured: the field characters' runs take a copy of the result's first run's properties (Word's result run had
none), and a split at the edge of a field's result unfolds the field too, as a complex field's is split there.

**D2, a tracked delete of an equation.** A tracked deletion that takes an equation whole marks it deleted where it
stands, in Word's form (`tracking.mts`, `markEquationDeleted`, from `deleteText`):
- each math run's content goes into a `w:del` in its `m:r` (`CT_MathRunTrackChange`), its `m:rPr` and `m:t` with it;
- each structure's `m:ctrlPr` holds a `w:del` around the run properties it had. A structure without properties is
  given them; the structures are section 51's list.
- An argument's own `m:ctrlPr` is left as it is.

The runs either side of the equation go in `w:del`s of their own, so `Paragraph.delete`, a `Range.delete` and a
row's or table's deletion all write what Word wrote in cases 7 to 10.
- `assertPlaceable` no longer refuses a tracked deletion that takes an equation (CR-012 phase 4's rule, amended there).
- A tracked `Range` replacement goes ahead, since it puts its text before the deletion, as Word's does (CR-014,
  check 52 cases 39 to 48). Before, it inserted its text and was then refused at the deletion.
- A tracked `Paragraph.insertText(..., 'Replace')` or `insertInlinePictureFromBase64(..., 'Replace')` taking an
  equation is still refused, before anything changes. Those put the new content after the deletion, and where Word
  puts it beside a deleted equation isn't measured.
- An equation that already holds a revision of its own (`equationRevisionIn`: a math run's, a structure's, an
  argument's, or a `w:ins` or `w:del` among its runs) goes into the run `w:del` whole, the form every equation got
  before. Word's form has no place for a deletion over another author's insertion in an `m:r`, and how Word deletes
  such an equation isn't measured. No deletion is refused for it, so a deletion across paragraphs or rows never
  stops halfway.

**F1, Accept All of an equation deleted whole.** `resolveMathRun` and `resolveMathStructure` now remove an `m:oMath`
they leave empty, and an `m:oMathPara` left with none (`dropEmptiedEquation`). A paragraph whose mark was deleted with
the equation is then empty, or joined to the next paragraph with nothing in it. An argument left empty stays.
- Word's save after the run, accepted here, matches Word's Accept All region for region.
- So does this package's own run, saved, then accepted and rejected.
- No fixture's resolution changes: the revisions goldens (96) and the 22 resolutions over fixtures holding
  equations are as before.
- docx4j's `Resolver.mathRun` and `mathStructure` left the empty `m:oMath` too. Told at Jason's word the same day,
  docx4j fixed it the same way (`Resolver.dropEmptiedEquation`, `ebb21c990` on `VERSION_17_3_5`, its CR-043 section
  16), with check 57's three saves copied into its core-tests as `revisions/core-ts/check57/` and
  `TrackedChangesWordTest` holding its Accept All and Reject All to Word's.

**F2, reading Word's form.** `mathTextOf` leaves out a structure whose own `m:ctrlPr` holds a revision the view hides
(a `w:del` in the accepted view, a `w:ins` in the original), its characters and its arguments with it
(`hidesStructure`). Word's form of a deleted equation now reads `''` in Simple Markup's rule, as the single-`w:del` form
does. Case 10 reads `keep10a  keep10b`.

**Tests:** `fields-equations.test.mjs` has nine tests:
- the shim's run against Word's, case for case: the markup of cases 1 to 4 and 7 to 10 is Word's, and Word read
  cases 5 and 6 as cases 7 and 8 now write them;
- this package's save after the run against Word's: equal except cases 5 and 6, which keep the file's form;
- that save and Word's, each accepted and rejected here, against Word's Accept All and Reject All, region for region
  (adjacent runs of the same properties joined, as Word's save joins them, its deleted math runs too);
- the readers on Word's saves;
- D1 on a `w:fldSimple` with `w:fldLock`, `w:dirty` and a bold result, through `insertParagraph` and through a line
  break;
- D2's equation holding another author's insertion, which goes into one `w:del`, and the replacements: a `Range`'s goes
  ahead, a `Paragraph`'s is refused with nothing changed.

`readers.test.mjs`'s equation test now has a tracked `Content` delete write a `w:del` in each math run, `m:rPr`
included, and Accept All take the equation. Suite 1,476 passed; typecheck passed.

**Still differing from Word's run:**
- a tracked region's text is Simple Markup's here and All Markup's in Word's run (CR-014 section 6.2);
- a change's `text` is docx4j's reader's (`E=mc2`), where Word's is the equation as it draws it;
- the shim has no `Range.fields`.

## 63. Writing into a content control showing its placeholder (proposed 2026-10-24)

*From docx4j-python's port of CR-012 section 18 and this package's `222cc20` (its CR-016 Phase B; its sections 11.6 item
1 and 11.11 item 2), sent 2026-10-24. Check 63 written the same day (Jason: "write check 63"), not run.*

**What docx4j-python found.**
- **Only `ContentControl.insertText` clears `w:showingPlcHdr`,** in both ports. Other writes into a placeholder
  control's content leave the flag on, so the text they write reads as no text:
  - `Paragraph.insertText` and `text` on a paragraph inside a block placeholder control;
  - `insertParagraph`;
  - a range's `insertText`.

  docx4j-python's user decided to keep parity until a Word measurement settles it, and then both ports change together.
- **A departure, decided there.** Where a paragraph holds a run-level control showing its placeholder, `paragraph.text =`
  is refused there, tracked or not, and nothing changes (`range.holds_placeholder`). Here the untracked setter replaces
  the paragraph's whole content, and the control and its binding go with it. The placeholder reads as no text, so
  nothing a reader returns shows the loss: `p.text = p.text` drops the control. docx4j-python's span path, like this
  package's, keeps the control. It would follow this package if a Word measurement says otherwise.

**What this package does** (probed 2026-10-24 on `A `, a run-level control showing its placeholder, ` B`):
- `Paragraph.text =`, untracked, drops the control and its binding. Tracked, it goes through `splice`, which keeps the
  control and marks its placeholder run deleted.
- `insertText(…, 'Replace')` on the paragraph or its `Content` range, and a `Whole` or `Content` range's `delete()`, keep
  the control. Untracked, its placeholder run goes, leaving an empty `w:sdtContent` with the flag still on. Tracked, the
  run is marked deleted inside the control.

Check 63's run through the Word shim (`placeholders.test.mjs` pins each case) found three defects besides:
- **F1:** a tracked `ContentControl.insertText` on a bound block control showing its placeholder (case 47) is refused
  by section 61's rule only after it has deleted the placeholder and cleared the flag. A refusal has to come before
  anything changes. Its untracked form (21) works. The root is that a tracked `insertText` on any block placeholder
  control (27, 28) writes the new text as a second paragraph, after the deleted one.
- **F2:** a run-level control's `Content` and `Whole` ranges are empty and sit at its start, since the placeholder reads
  as no text. So text written to them lands outside the control, in the run before it untracked (15, 16, 18) and beside
  the control tracked (41, 42, 44). The `Content` range's `delete()` deletes nothing (17, 43).
- **F3:** a tracked write into a block control still showing its placeholder reads as text (33, 49). The same write
  untracked reads as no text (7, 23). And a tracked `ContentControl.insertText` on a run-level control (39) reads the
  control's `text` as `''` where its paragraph reads `NEW39`.

**To measure.** Check 63 asks what Word does, case for case:
- does the control stay?
- does Word clear `w:showingPlcHdr` and drop the Placeholder Text style?
- where does the text land, what do the readers say, and what is marked under tracking?
- what does a bound control's node hold?

It also asks what Word shows for the two states this package leaves after a delete, a control showing its placeholder
with no placeholder text (run-level, an empty `w:sdtContent`; block-level, an empty paragraph). Office JS has no
`Paragraph.text` setter; its nearest write is `paragraph.insertText(…, 'Replace')`, which check 63 measures (cases 19,
26, 45 and 52, run-level).

**Proposal**, once the run is back:
- each write follows Word: the flag and the style cleared where Word clears them, and the control kept or taken as Word
  keeps or takes it;
- the untracked `Paragraph.text =` goes through `splice`, as the tracked one does, so the setter and `insertText(…,
  'Replace')` agree, unless Word shows otherwise;
- F1 to F3 fixed to Word's answers;
- docx4j-python told of each, so both ports change together.

### 63.1 Check 63 written (2026-10-24)

`test/fixtures/check63/` (`build.mjs`, `check63-script-lab.js`, `.html`); the share's `__tmp/63/`; `test/README.md`
check 63 has the steps.
- **The file:** 54 regions, each `BEGIN<n> <op> <shape> <mode>`, one control tagged `c63-<n>` showing Word's own
  placeholder text, and `END<n>`.
  - The shapes: block-level, run-level between two words, and each as a `w:text` control bound to an empty node.
  - The writes, each `NEW<n>`, untracked (cases 1 to 26) and tracked (27 to 52): through the control (`insertText`
    `'Replace'` and `'End'`, `insertParagraph` `'End'`); its `Content` range (`insertText` `'Replace'` and `'End'`,
    `delete()`); its `Whole` range (`insertText` `'Replace'`, run-level); and its paragraph (`insertText` `'Replace'`,
    `'Start'` and `'End'`, `insertParagraph` `'After'` and `'Before'`, the `Content` range's `delete()`).
  - Cases 53 and 54 are written nothing.
- **The snippet:** "Report only" reads every region, changing nothing. "Run the check" gives each case its write, with
  Track Changes on for a tracked case and off otherwise, then reads the region: its paragraphs' text, its OOXML, the
  control's reads, and a bound control's node.
- **The saves:** Word's save of the file as it opened (`63-opened-word365.docx`) and after the run
  (`63-run-word365.docx`).
- **The test:** `placeholders.test.mjs` holds the file and snippet to each other, and pins the shim's run case by case,
  for comparison with Word's.

### 63.2 Check 63's run (2026-10-24)

Jason ran it in Word 365 (16.0.20326.20232, PC; Script Lab). Word opened the file without a problem, and opened its own
save after the run without one. The JSONs are `test/fixtures/check63/63-placeholders-word365-report.json` and
`-run.json`. Word's two saves are in `test/check63/` with a SHA-1 manifest: the file as opened, saved as
`63-placeholders-word365.docx` (step 2's file), and after the run, `63-run-word365.docx`. Office JS refused none of the 52
writes.

**As opened**, Word kept every control as written (adding `w:sdtEndPr`).
- Cases 53 and 54 show an empty control: a control showing its placeholder with no placeholder text. Word itself leaves
  that state after a control's `Content` range is deleted (6, 17).
- Office JS reads every control as no text, `placeholderText` as `null` (no glossary part) and `showingPlaceholderText`
  as `undefined`. The shim reads every region as Word does.

**A text write that reaches the control's content replaces the placeholder and clears `w:showingPlcHdr`,** at any
location ('Replace', 'Start', 'End') and by any route:
- the control's `insertText` (1, 2, 13, 14);
- its `Content` range's (4, 5, 15, 16);
- a block control's paragraph's (7, 8, 9);
- bound controls the same (21 to 25).

The new text takes the placeholder run's properties:
- **In a rich text control, the Placeholder Text style stays.** Where the write is the control's `insertText(…, 'End')` or
  the paragraph's `'Start'` or `'End'`, Word adds `w:color w:val="auto"` beside the style (2, 8, 9, 14). A `'Replace'`,
  and the `Content` range's writes, don't add it (1, 4, 5, 7, 13, 15, 16).
- **In a bound `w:text` control, the style goes:** the run has no properties (21 to 25).

The exception is the control's `insertParagraph(…, 'End')` (3). It replaces the placeholder with its paragraph's text,
in the one paragraph, but leaves the flag on, so Word too reads it as no text (`text` `''`).

**A paragraph inserted beside a block control's only paragraph** (`insertParagraph` `'After'` or `'Before'`, 10 and
11) goes outside the control. The control keeps its placeholder and flag, and Word saves it as a run-level control
inside its paragraph.

**A Replace or delete over the whole control takes it:**
- **Run-level controls:**
  - the paragraph's `insertText(…, 'Replace')` (19, and 26 bound) leaves `<w:p><w:r><w:t>NEW19</w:t></w:r></w:p>`;
  - the paragraph's `Content` delete (20) leaves an empty paragraph;
  - the control's `Whole` range `insertText(…, 'Replace')` (18) leaves `NEW18` in its place.
- **Block-level:** the paragraph's `Content` delete (12) takes the block control and leaves an empty paragraph.
- **The control's own `Content` range delete** keeps it, emptied, with the flag on (6, 17).

**Tracked** (27 to 52), the same rules, in Word's markup:
- **A write into the control** (27, 28, 30, 31, 33 to 35, 39 to 42, 47 to 51) puts `w:ins` of the new text first, then
  `w:del` of the placeholder run, in one paragraph, and clears the flag.
  - Where Word adds the colour untracked, the inserted run records the change in a `w:rPrChange` (28, 35, 40). A tracked
    paragraph `'Start'` (34) adds none.
  - In a bound control, both runs record the style's removal in a `w:rPrChange` (47 to 51).
- **The control's `insertParagraph`** (29) does the same, but leaves the flag on.
- **A Replace or delete over the whole control** marks the control deleted (38, 44, 45, 46, 52):
  - `w:customXmlDelRangeStart` and `End` around it and inside its content, as check 54 found for a tracked delete holding
    a whole control;
  - its placeholder marked deleted, and the flag left on;
  - a Replace's insertion first, before the deleted text (45, 52) or before the control (44).
- **The control's own `Content` delete** (32, 43) marks the placeholder deleted, and the flag stays on.
- **A paragraph inserted beside** (36, 37) goes outside the control, with the new paragraph mark marked inserted.

**A bound control's node:** every write left it empty, in Office JS's read straight after the write and in Word's save
(21 to 26, 47 to 52). In check 56, Word's writes into a bound control holding a value did reach its node.

**Reopened** (Jason's screenshots of `63-run-word365.docx`, the same day), Word refilled each bound control from its
empty node:
- Cases 21 to 25 and 47 to 51 show empty controls, so Word's own writes into them were lost.
- The tracked ones show no change bar, so their revisions went too.
- Cases 26 and 52, where the write took the control, show `NEW26` and `NEW52`.

**This package** differs in 44 of the 52 writes (`placeholders.test.mjs` lists them):
- only `ContentControl.insertText` clears the flag;
- that write drops the Placeholder Text style, where Word keeps it in a rich text control;
- F2 puts a run-level control's range writes outside it;
- a Replace over a paragraph keeps an emptied run-level control, and a tracked one leaves it unmarked;
- F1 writes a tracked `insertText` as a second paragraph;
- `insertParagraph` beside a block control's paragraph goes inside the control;
- `ContentControl.insertText` writes a bound control's node (21, 24), where Word leaves it empty.

The eight writes that agree are the `Content` range deletes of a block control (6, 32), a bound control's own `insertText`
(21, 24), and four tracked writes over a whole control (38, 45, 46, 52). The markup of those four still differs: this
package writes no `w:customXmlDelRange` there, and puts a Replace's insertion last.

**For docx4j-python's two questions:**
- **Its item 2:** yes. Word clears the flag for every text write into the control's content, but for the control's own
  `insertParagraph`. It drops the Placeholder Text style only in a bound plain-text control.
- **Its item 1:** Word takes the control. Over a paragraph holding a run-level control showing its placeholder,
  `insertText(…, 'Replace')` removes the control untracked and marks it deleted tracked. This package's untracked
  `Paragraph.text =` gives Word's result. Its `insertText(…, 'Replace')`, which keeps an emptied control, doesn't, and
  nor does docx4j-python's refusal.

### 63.3 Decisions (proposed 2026-10-24)

- **D1, the flag.** Every text write that reaches the control's content replaces the placeholder and clears the flag:
  the control's `insertText`, its `Content` range's, and a block control's paragraph's, at any location. The control's
  `insertParagraph` replaces the placeholder and leaves the flag on, as Word does. *Recommended: as Word.*
- **D2, the formatting.**
  - (a) Word's markup as measured: the placeholder run's properties kept, so a rich text control keeps the Placeholder
    Text style; `w:color w:val="auto"` where Word adds it; the style dropped in a bound plain-text control; and under
    tracking, the `w:rPrChange` Word records.
  - (b) The style rule only: kept in a rich text control, dropped in a bound plain-text one, with no colour added.

  *Recommended: (a).* The difference shows: Word's `'End'` writes read black, and (b) leaves them in the style's grey.
- **D3, a Replace or delete over the whole control** (docx4j-python's item 1). A paragraph's `insertText(…, 'Replace')`,
  a run-level control's `Whole` range Replace and a paragraph's `Content` delete take a control showing its placeholder.
  Tracked, the control is marked deleted in Word's `w:customXmlDelRange` form (`markHolderDeleted`, CR-014 phase 3), the
  insertion first. The untracked `Paragraph.text =` keeps its result, and `insertText(…, 'Replace')` and the tracked
  setter come to it. *Recommended: as Word.* docx4j-python's refusal then departs from Word, and it is told.
- **D4, a run-level control's ranges (F2).** Its `Content` range is inside the control, and its `Whole` range around
  it, so a write lands where Word's does and a `Content` delete empties it. *Recommended: as Word.*
- **D5, a tracked write into the control (F1, F3).** One paragraph: the insertion, then the deletion of the placeholder
  run, and the flag cleared. F1's late refusal goes with the second paragraph, and F3's reads follow from D1.
  *Recommended: as Word.*
- **D6, a paragraph inserted beside a block control's only paragraph.**
  - (a) Outside the control, with the control made run-level, as in Word's save.
  - (b) Outside the control, which stays block-level.

  *Recommended: (b).* The reads agree with Word's run either way, and changing a control's level is a larger change
  that no reader here needs. What Word does beside a block control not showing its placeholder is unmeasured.
- **D7, a bound control's node.** Word's writes left it empty, and Word lost them when it reopened its own save. This
  package's `ContentControl.insertText` writes the node (21, 24). Its range and paragraph writes don't (22, 23, 25), so
  under D1 their text would show until Word reopened the file, then be lost as Word's was.
  - (a) Every text write into a bound control writes its node, as `ContentControl.insertText` does here already, so the
    write survives Word's reopen.
  - (b) Follow Word, and write no node.

  *Recommended: (a).* Word's own result loses the write. Check 56 saw Word's writes reach a node holding a value, so the
  empty node is likely Word's quirk with a control showing its placeholder.

**Size:** about a day.

### 63.4 Check 64 written (2026-10-24)

Jason, on the run: "does the observed behaviour surprise you, or make sense?" Most of it fits one model. Word keeps the
placeholder as real characters, which Office JS's text reads hide, and a control is a range over the text, whose level
is how Word saves it. Under that model:
- a write into the content clears the flag;
- a range over the whole control takes it (and F2 comes of this package's treating the placeholder as zero-width);
- a paragraph inserted beside a block control leaves it run-level.

Three things don't fit:
- the `w:color w:val="auto"` Word adds to some writes and not others (D2);
- the flag `insertParagraph` leaves on;
- the bound nodes left empty, and the writes lost on reopening (D7).

Check 63's controls had no `w:placeholder` and the file no glossary part, as no Word-made file has, so the first and
the last may come of the file. Jason: "let's do check 64".

**Check 64** (`test/fixtures/check64/`; the share's `__tmp/64/`; `test/README.md` check 64 has the steps):
- **Word's form.** Every control is as Word saved one in check 34 (`fixtures/revisions/check34/34a-mapped.docx`):
  `w:placeholder` naming `DefaultPlaceholder_-1854013440`, and that file's glossary parts, copied unedited.
  - Check 63's writes are given again, untracked and tracked: to a block control showing its placeholder (nine writes,
    the control's `insertText` at `'Start'` among them), and to a run-level one (five).
- **Controls Word makes.** For 14 cases the snippet makes the control itself with `insertContentControl`, tracking off,
  around an empty paragraph or at a point in one. It reports what Word made, then writes.
- **The node.** Bound `w:text` controls are given `insertText(…, 'Replace')` through each route: showing their
  placeholder over an empty node, and showing a value their node holds. After the run Jason reopens the save and says
  what the bound controls show.

**What it decides.**
- **D2:** whether the style and the colour are Word's rule, or its answer for a file without a glossary.
- **D1:** whether a Word-made control's `insertParagraph` leaves the flag on too.
- **D7:** whether a write reaches the node once the control holds a value, so that the empty node comes of the
  placeholder.

Through the shim, check 63's answers come again case for case, and a control the shim makes shows no placeholder
(`placeholders.test.mjs`).

### 63.5 Check 64's run (2026-10-24)

Jason ran it in Word 365 (16.0.20326.20232, PC; Script Lab). Word opened the file and its save after the run without a
problem.
- The JSONs are `test/fixtures/check64/64-placeholders-word-word365-report.json` and `-run.json`.
- Word's saves are in `test/check64/` with a SHA-1 manifest: as opened (`64-opened-word365.docx`) and after the run.
- Reopened, every bound control showed `NEW<n>` (Jason's screenshot).
- Office JS refused none of the 52 writes.
- During the run, the first control blinked rapidly. Every result is as expected. Most likely Word redraws as the snippet
  lists every control in the document, several times a case, and the first control is the one in view; that is a guess,
  not measured.

**In Word's form the placeholder is not content:**
- **As opened**, `placeholderText` reads the glossary's text, `Click or tap here to enter text.` (`null` in checks 58 and
  63, without one).
- **Untracked, every write takes the placeholder away and clears the flag**, by every route and at every location
  (1 to 14). The new text is a plain run: no Placeholder Text style and no colour.
  - The control's `insertParagraph` does the same (6): the placeholder's paragraph is left empty, and the new paragraph
    follows it.
  - A run-level control's `Content` range writes inside it (13, 14).
- **Tracked, only the insertion is recorded** (22 to 42): `w:ins` of the new text, and the placeholder gone with no
  `w:del`. The control's `insertParagraph` records its new paragraph mark as inserted (27).
- **Controls Word makes** with `insertContentControl` (15 to 21, 36 to 42; a run-level one at the point after
  `PLAIN<n>A`, which Office JS took) show the placeholder: `Click or tap here to enter text.` in the Placeholder Text
  style, with `w:placeholder`. In Word's save every one names `DefaultPlaceholder_-1854013440`, as check 64's own do, so
  Word's own controls are this form. (The other names in the JSON are those of `getOoxml`'s own glossary.) The writes
  then go as for the file's controls.
- **Every write reached a bound control's node** (43 to 52), a placeholder's empty node as much as a value's. That holds
  in Office JS's read straight after the write and in Word's save, and on reopening the controls show the writes.

**So every oddity of check 63 comes of a placeholder without `w:placeholder` and a glossary entry:**
- the style kept and the colour added;
- `insertParagraph`'s flag left on;
- the placeholder marked deleted under tracking;
- the node left empty, and the write lost on reopening.

Without the reference, Word treats the placeholder's runs as the control's content. That bare form is what docx4j's
binding writes for an empty value: `placeholder.xml`'s run and `w:showingPlcHdr`, while its `bind.xslt` drops any
`w:placeholder` "so missing data does not result in Click here to enter text in Word". It is also what this package's
`placeholderText` setter and binding passes write, though `applyBindings` here keeps a `w:placeholder` already in the
file.

Check 64 doesn't separate whether Word needs the reference alone or the glossary entry too.

**This package** differs in 28 of the 52 writes (`placeholders.test.mjs` lists them):
- only the control's own `insertText` clears the flag;
- F2 puts a run-level control's `Content` writes outside it;
- under tracking it marks the placeholder deleted, or writes a second paragraph (F1);
- the controls it makes show no placeholder.

### 63.6 Decisions, revised after check 64 (proposed 2026-10-24)

These supersede section 63.3's. There are two forms: Word's, where the control's `w:placeholder` names a glossary
entry, and the bare form, without one.

- **D1, the flag.** Every text write that reaches the control's content clears it, in both forms. The control's
  `insertParagraph` clears it in Word's form and leaves it on in the bare form, as Word does. *Recommended: as Word, by
  form.*
- **D2, the formatting.** In Word's form, the new text is plain and the placeholder's runs go. For the bare form:
  - (a) as Word: the run's properties kept, so the Placeholder Text style stays, with `w:color w:val="auto"` where Word
    adds it;
  - (b) Word's form's rule here too.

  *Recommended: (a).* The bare form is the one D8 would stop this package writing.
- **D3, a Replace or delete over the whole control** takes it, as check 63 measured, in Word's tracked markup.
  Check 64 didn't measure it in Word's form; there it is taken to be the same. *Recommended: as Word.*
- **D4:** a run-level control's `Content` range is inside it, in both forms. *Recommended: as Word.*
- **D5, a tracked write into the control:** one paragraph, in both forms. In Word's form only the insertion is recorded;
  in the bare form the insertion, then the placeholder's deletion. *Recommended: as Word, by form.*
- **D6:** as section 63.3, (b).
- **D7, the node.** Every text write into a bound control writes its node. In Word's form that is Word's behaviour. In
  the bare form it departs from Word, whose own writes are lost on reopening. *Recommended: (a).*
- **D8 (Jason, 2026-10-24: "should we alter docx4j and core-ts to produce placeholders matching Word's check 64 form?")**
  This package writes placeholders in Word's form: the `placeholderText` setter, an empty value in the binding passes,
  and `insertContentControl`.
  - The control gets `w:placeholder` naming `DefaultPlaceholder_-1854013440`, or an entry of its own for other text.
  - The glossary part and entry are added where they are missing.
  - `placeholderText` reads the glossary's text, as Word does.
  - `insertContentControl` on an empty range makes a control showing the placeholder, as Word's does.

  docx4j's counterpart is its binding: keep `w:placeholder`, and write the reference for an empty value. That is
  docx4j's to decide, through its session. *Recommended: yes, after a check 65* that settles three things:
  - whether Word needs the glossary entry or only the reference;
  - whether a minimal glossary part (the document part alone, one entry) is enough;
  - how Word names and stores an entry for other text.

**Decided 2026-10-24** (Jason: "yes", to taking D1 to D8 as recommended): D1 and D3 to D5 as Word, by form; D2 (a); D6
(b); D7 (a); D8 yes, after check 65. Not yet implemented.

### 63.7 Check 65 written (2026-10-24)

Jason: "write check 65" (with D1 to D8 decided). D8 has this package write placeholders in Word's form. Check 64's
controls named Word's default entry, and the file had Word's whole glossary, six parts. Check 65 settles how little of
that Word needs (`test/fixtures/check65/`; the share's `__tmp/65/`; `test/README.md` check 65 has the steps).

**Two files**, each giving check 64's telling writes:
- **`65a-reference-only.docx`:** the controls name `DefaultPlaceholder_-1854013440`, and the file has no glossary part.
- **`65b-minimal-glossary.docx`:** a glossary written here, the glossary document part alone. It holds that entry (Word's
  `w:docPartPr`, as check 34's glossary has it) and one of its own text, under a name of Word's kind.
  - A control shows that entry's text.
  - Another control names an entry the glossary hasn't.

**The writes:**
- the control's `insertText(…, 'End')`, whose style tells the forms apart;
- its `insertParagraph`, whose flag does;
- a tracked `Replace`, whose `w:del` does;
- a bound control's `insertText` and a run-level bound control's `Content` range write, whose node does;
- `placeholderText` set through Office JS, to see where Word keeps text of its own;
- a control made by `insertContentControl` in each file, to see what glossary Word adds where there is none;
- the last case in each file (docx4j CR-063's question, added the same day): a bound control in the bare form. The
  snippet leaves it alone, and Jason types into it by hand, to see whether a typed value reaches the node where Office
  JS's writes didn't.

If 65a behaves as check 64, a reference is all Word needs, and docx4j's counterpart is the reference alone. If only 65b
does, D8 writes the glossary document part, and no more.

Through the shim, check 63's answers come again whatever the glossary holds (`placeholders.test.mjs`).

**From docx4j-python's probe** (2026-10-24): on a run-level control holding text, its port writes a `Content` range's
`insertText(…, 'Start')` before the control. This package writes it inside, so F2 here is a placeholder's alone.

### 63.8 Check 65's run (2026-10-25)

Jason ran check 65 in Word 365 16.0.20326.20232 (PC); neither file nor Word's saves gave a problem on opening. Where the
results are:
- the JSONs: `fixtures/check65/65a-reference-only-word365-report.json` and `-run.json`, and the same for `65b-minimal-glossary`;
- Word's saves: `test/check65/`, with a SHA-1 manifest.

Reopened, 65a's save after the run showed `NEW4`, `NEW5` and `TYPED10`, and 65b's showed `NEW4` and `NEW5`. On opening
65b, case 11 showed `Enter the name.`, and case 13 its own run, `Click or tap here to enter text.`, both in the style.

**What Word needs:**
- **The reference gives Word's form while the file is open.** In 65a, with no glossary part, every write gives check 64's
  answer:
  - the flag cleared, and no Placeholder Text style;
  - a tracked Replace recorded as an insertion only;
  - both bound nodes written.

  Check 63's controls differ from 65a's only in having no `w:placeholder`, so the reference alone tells the forms apart.
  A reference to an entry the glossary lacks does the same (65b's case 12).
- **Only an entry keeps the reference through a save.** Word's save drops every `w:placeholder` naming an entry no
  glossary holds. 65a's save on opening keeps none of its nine, and 65b's drops case 13's. Reopened, such a file is in
  the bare form, with check 63's answers. The references to 65b's two entries survive.
- **A glossary of the document part alone is kept, but its entries lose the Placeholder Text style.**
  - Word keeps 65b's two entries, and adds the glossary's settings, styles, web settings and font table parts (and
    footnotes and endnotes parts to the main document).
  - The new styles part has no Placeholder Text, and the entries' runs come back without the style.
  - A control Word makes from the default entry then shows the text unstyled (65b's case 9). 65a's, made from a glossary
    Word wrote itself, has the style.

  So a glossary written here needs a styles part holding Placeholder Text.
- **Placeholder text of a control's own is a new entry.** Setting `placeholderText` (case 6) adds an entry:
  - named with 32 upper-case hex digits (`772D1FBFBAA34077B5ACDF4B860282AE` in 65a), with a `w:guid` of its own;
  - with the default entry's `w:docPartPr` (category General, gallery placeholder, type `bbPlcHdr`, behaviour content);
  - its body one paragraph with one run in the Placeholder Text style.

  The control names the new entry and shows its text in the style, the flag still on. The entry it named before stays.
  In 65a Word made the glossary for it: six parts, as check 34's, its styles part holding Placeholder Text as the main
  document's defines it.
- **A control Word makes names the default entry,** and Word adds the entry where the glossary lacks it (65a's case 9),
  with a `w:guid` new to the file.
- **Office JS's `placeholderText` reads the entry the control names.** It reads the default entry's text in 65b, and
  `Enter the name.` for cases 10 and 11. It reads `null` where the glossary lacks the entry: every control in 65a, and
  65b's cases 12 to 14.

**Typed by hand** (docx4j CR-063's question):
- In 65a, `TYPED10` typed into the bare-form bound control after the run replaced the placeholder and cleared the flag
  and the style. It reached the node: Word's save holds `<value10>TYPED10</value10>`. So typing reaches the node where
  Office JS's `insertText` (check 63) did not.
- In 65b the typing at step 8 went into case 10, so the run's save leaves case 14 as built. Jason then typed `TYPED14`
  into case 14 in that save, reopened, and saved it (`test/check65/65b-reopened-typed-word365.docx`). The save went over
  the share's copy of the run's save; the repository's copy, taken before, is the run's. While he typed, the screen
  showed the text inside the placeholder, `Click or tapTYPED14 here to enter text.`. Word's save holds `TYPED14` alone,
  in the control and in the node, with the flag cleared.
- **Word gave the typed-into bare control a glossary entry.** In that save, case 14 names a new entry holding the
  placeholder it showed, in the style. In the same session, with nothing typed into them, Word also gave entries of
  their own, each holding the text the control showed, to:
  - cases 7, 8 and 9, moved off the default entry;
  - case 13, whose reference Word's first save had dropped.

  Each such entry's paragraph names a paragraph style of the entry's own name, which Word added to the glossary's
  styles, and the custom entry got the Placeholder Text style back. This was one session, not repeated, so it is what
  Word did there, not yet a rule.

Between Report only and Run, a stray keystroke took the first letter of 65a's title (the run reads `heck 65a…`, and so
does Word's save). No case reads the title.

**This package** (the shim on both files) reads both as Word does, but for `placeholderText`: it reads the runs, where
Word reads the entry. After the writes it differs from Word in cases 2, 3, 5 and 9 of each file:
- 2: the flag `insertParagraph` leaves (D1);
- 3: the tracked Replace's deletion (D3);
- 5: the run-level control's `Content` range (F2);
- 9: the made control, showing no placeholder (D8).

`placeholders.test.mjs` pins both of Word's runs, its saves and the shim's differences.

### 63.9 D8 settled; D9 proposed (2026-10-25)

**D8, as check 65 sets it.** The form is the reference's: a control naming any entry writes in Word's form, and D1 to
D5's answers by form go by `w:placeholder`. Where this package writes a placeholder:
- the control names its entry in `w:placeholder`: `DefaultPlaceholder_-1854013440` for Word's default text, else an
  entry of its own, named with 32 upper-case hex digits (a new GUID's);
- the glossary holds the entry, added where missing: the default entry's `w:docPartPr` with a `w:guid` of its own, and
  a body of one paragraph, one run in the Placeholder Text style;
- the glossary's styles part holds Placeholder Text (as the main document's, else Word's: based on Default Paragraph
  Font, colour `666666`);
- `placeholderText` reads the entry the control names, `null` where the glossary lacks it. Setting it adds an entry and
  leaves the old one.

**D9: how much glossary to write where the file has none.**
- (a) The glossary document part and a styles part holding Placeholder Text, with the relationship between them: the
  least both checks point to. Not measured: that Word keeps the style when the glossary has a styles part.
- (b) Word's six parts, as in 65a's save after the run. Measured, since check 64's glossary was Word's, but this package
  would write Word's settings, web settings and font table, which no placeholder needs.

*Recommended: (a), after a check 66* with one file holding (a)'s glossary. Check 66 can also reopen Word's save of that
file, type into a control and save again, to see whether Word keeps the controls on the default entry. In 65b's reopened
save it moved four controls off it.

### 63.10 Check 66 written (2026-10-25)

Jason: "yes", to committing check 65 (`ae9215f`) and writing check 66 for D9 (`test/fixtures/check66/`; the share's
`__tmp/66/`; `test/README.md` check 66 has the steps). Two files, one for each of D9's options:
- **`66a-glossary-with-styles.docx`:** D9 (a). The glossary document part holds the default entry, its text in the
  Placeholder Text style. A styles part, related from it, holds that style and Default Paragraph Font, as Word defines
  them in check 34's glossary.
- **`66b-word-glossary.docx`:** D9 (b). Check 34's glossary, Word's six parts, unedited (check 64's).

The same six cases in each:
- a control left alone, whose reference a reopened save should keep;
- a control holding text whose content the snippet deletes, and one the snippet makes. Both bring the entry onto the
  page, so whether they show it grey shows whether Word kept the entry's style;
- `placeholderText` set, a new entry in that glossary;
- a bound control in Word's form and one in the bare form, both typed into by hand once Word's save after the run is
  reopened.

The save on reopening, before any typing, and the save after it show which of the two moved controls off the default
entry in 65b.

If 66a keeps the style and the references as 66b does, D9 is (a). If only 66b does, it is (b).

Through the shim the two files give the same answers: the emptied control and the made one show no placeholder
(`placeholders.test.mjs`).

### 63.11 Check 66's run (2026-10-25)

Jason ran check 66 in Word 365 16.0.20326.20232 (PC); neither file nor any of Word's saves gave a problem on opening. Where
the results are:
- the JSONs: `fixtures/check66/66a-glossary-with-styles-word365-report.json` and `-run.json`, and the same for
  `66b-word-glossary`;
- Word's saves: `test/check66/`, with a SHA-1 manifest. For each file there are four: on opening, after the run, on
  reopening that save with nothing typed, and after typing.

After the run, cases 3 and 4 showed their placeholders grey in both files. Typed by hand, `TYPED2` and `TYPED6` each
replaced the placeholder.

**The two files gave the same answers at every step:**
- **On opening,** Word kept the entry in the Placeholder Text style. It completed the glossary to Word's six parts, its
  styles part holding Normal, Default Paragraph Font, Table Normal, No List and Placeholder Text. The glossary
  document, styles, font table and relationships parts Word saved are the same for both files. Only the settings and
  web settings differ: Word wrote 66a's own settings in compatibility mode 12, against check 34's 15. No placeholder
  reads either part.
- **In the run:**
  - deleting the content of a control holding text (3) brought the default entry back, grey, with the flag on;
  - a control Word made (4) named the default entry and showed it grey;
  - `placeholderText` set (5) made an entry of its own beside the default.
- **Reopened and saved with nothing typed,** every reference stayed as it was.
- **Typed by hand:**
  - the bound control in Word's form (2) took `TYPED2`, kept its reference and cleared its flag;
  - the bare-form control (6) took `TYPED6` and was given no entry;
  - both nodes were written.

So 65b's reshuffle came from its glossary, whose entries had lost their style, not from reopening or typing.

Office JS's `getOoxml` names a new 32-hex-digit entry for a control each time it is called (cases 3 and 4 name a
different one in each call), where Word's save keeps the default entry. Its OOXML is no evidence of a control's
reference.

**This package** (the shim on both files) reads both as Word does. After the writes it differs in cases 3 and 4, where it
shows no placeholder (D8). `placeholders.test.mjs` pins Word's runs, its eight saves and the shim's differences.

**D9: (a), as recommended; check 66 bears it out.** Where a file has no glossary, this package writes:
- the glossary document part, holding the entries;
- a styles part, holding Placeholder Text and Default Paragraph Font as Word defines them;
- the relationship between the two.

Word completes the rest on save.

**Decided 2026-10-25** (Jason: "D9 (a) agreed"). Not yet implemented.

**Later, a caution on Word's session** (docx4j-python's CR-019 section 14, 2026-10-25). In one Word session, a file
docx4j-python wrote in D9 (a)'s form had six of its eight placeholders moved onto new 32-hex entries on the first Save
As. Its user had first opened that package's saves of checks 63 to 68, whose glossaries hold entries of the same names
under other GUIDs. Then the same file, byte for byte, kept every reference in a fresh session, and so did five variants
of it. So the reshuffle came of Word's session, not of the file. The guess, unmeasured, is that Word reconciles
same-named building blocks across the documents open in one session. 65b's reshuffle came within one session too.
Check 66, whose references were all kept, ran in a fresh one. A check of a glossary is to be run in a fresh Word
session.

### 63.12 Implemented (2026-10-25)

Jason: "implement section 63", with D1 to D9 decided (sections 63.6, 63.9 and 63.11). Through the Word shim, this package
now gives Word's answers in every write of checks 63, 64 and 66 and in all but one of check 65's, as the snippets read
them (`placeholders.test.mjs`). Until now it differed in 44, 28, 8 and 4 of them.

**The form.** `ContentControl.placeholderEntry` (an extension) is the entry the control's `w:placeholder` names. With
one, the control is in Word's form; without one, it is in the bare form. `placeholders.mts` holds the form's helpers
and the glossary's entries.

**One write for every route (D1, D2 (a), D5).** A text write that reaches a control showing its placeholder goes through
`ContentControl.writePlaceholder` (internal). Its routes:
- the control's `insertText`;
- its `Content` range's `insertText`;
- a block control's paragraph's `insertText`, `text =` and `splice`.

The placeholder's runs come out, and the text takes their place in one paragraph, with the flag cleared:
- **Word's form:** the runs go untracked and the text is plain. Under tracking only the insertion is recorded.
- **The bare form:** the text takes the runs' properties.
  - The Placeholder Text style stays, but goes in a bound plain-text control.
  - `w:color auto` is added where Word added it: the control's `'End'`, the paragraph's `'End'`, and its `'Start'`
    untracked. Check 63's case 34, tracked, has none.
  - Under tracking the insertion comes first, then the runs marked deleted, the change to their properties recorded in a
    `w:rPrChange` (check 63's cases 28, 35, 40 and 47 to 51).
- **The control's `insertParagraph('End')`, or `'Start'`:**
  - in the bare form the text goes in the placeholder's place, in its paragraph, with the flag left on (cases 3 and 29);
  - in Word's form the placeholder goes, its paragraph is left empty, and the new paragraph follows (check 64's 6 and 27).

F1 and F3 go with it: the tracked write is one paragraph, and it reads as text.

**D4.** A control's `Content` and `Whole` ranges carry the control (`Range.ofControl`, internal), since a run-level
control showing its placeholder, or holding nothing, has no width of its own:
- their writes go inside it (F2), an empty run-level control's too (check 64's cases 21 and 42);
- a `Content` delete keeps the control and its flag; in the bare form its runs go, marked deleted under tracking (check
  63's 6, 17, 32 and 43).

**D3.** `ContentControl.takeWhole` (internal) takes a control showing its placeholder that a write holds whole:
- a paragraph's Replace or `Content` delete over a run-level control (`Paragraph.spliceText` untracked, `deleteText`
  tracked; any span holding one whole, by the span's edges);
- a run-level control's `Whole` range Replace, or delete;
- a paragraph's `Content` delete over a block control's only paragraph.

Untracked the control goes, a block control leaving its paragraph, emptied, in its place. Tracked it is marked deleted in
Word's `w:customXmlDelRange` form (`markHolderDeleted`), with its placeholder in a `w:del` inside. A Replace puts its
insertion first: before the control, or before the paragraph's deleted text. For that, a tracked `Paragraph.insertText(…,
'Replace')` now goes through its `Content` range's Replace, as Word's does (check 63's 33, 45 and 52), where it put the
deletion first. Section 62.2's refusal of one over an equation goes with it, since the text no longer goes after the
deletion; it writes the equation deleted in Word's form, as a range's Replace does.

**D6 (b).** A paragraph inserted beside the only paragraph of a block control showing its placeholder goes outside the
control, which stays at block level.

**D7.** `Paragraph.splice` writes the node of every bound control around the span (`boundControlsAt`), where the XPath
engine is warm, so every route writes it, not only the control's `insertText`. In the bare form this departs from Word,
which left the nodes empty and lost the writes on reopening (check 63).

**D8.**
- **`placeholderText`** reads the named entry's text, `null` in the bare form or where the glossary lacks the entry. The
  Office JS subset's type is now `string | null`; @types/office-js says `string`, and Word reads `null`.
- **Setting it** names `DefaultPlaceholder_-1854013440` for Word's default text, else a new entry named with 32 hex
  digits. A control showing its placeholder, or holding nothing, shows the text. A control holding content keeps it, and
  only its reference changes, where the setter used to refuse.
- **`showPlaceholder()`** (an extension) shows the named entry, else Word's default, which the control is made to name.
- **The binding pass:** an empty value shows the placeholder, where docx4j's form wrote `Click here to enter text.` with
  no reference. This holds for a text control, or any control naming an entry; another kind keeps docx4j's run.
- **`insertContentControl`** on an empty paragraph, or at a point, makes a rich text or plain text control showing the
  default entry.
- **In Word's form, a control emptied** by its `Content` range's delete, untracked, shows its entry again (check 66's
  case 3).
- `w:showingPlcHdr` is written without `w:val`, as Word writes it.

**D9.** `pkg.glossaryEntries` (an extension):
- **Reading:** the entries are read privately when a body is first read (`getBody`, `Word.run`), so an untouched glossary
  is saved byte for byte.
- **Writing:** the entries written since wait for the save, which:
  - makes the glossary document part where the file has none, with its relationship and content type;
  - adds each entry in Word's form (check 65's), with a `w:guid` of its own;
  - makes the glossary's styles part, or completes it, with Default Paragraph Font and Placeholder Text as Word defines
    them. A styles part holding both stays untouched.

A control naming an entry that the glossary lacks, given its placeholder by the binding pass, has that entry written,
with the default text, so its reference survives Word's save. (Since section 63.18 such a control is given Word's
default entry instead, as docx4j's CR-063 has it, and shows a copy of the entry's content.)

**Unmeasured choices.** Each follows the measured case nearest it:
- the control's `insertText(…, 'Start')` in the bare form adds the colour, as `'End'` does;
- a run-level control's `Whole` delete takes it, as its Replace does;
- in Word's form a `Content` delete of a control showing its placeholder changes nothing;
- D3 is for controls showing their placeholder. A paragraph's Replace over a run-level control holding text keeps the
  control, emptied, as before;
- `placeholderText = ''` names the default entry;
- `Body.insertContentControl` and a range across paragraphs make controls as before.

**Still differing from Word:**
- check 65's 65b, case 9: Word showed its made control unstyled, its glossary having lost the style;
- D6 (b) and D7's bare form, as decided;
- not a placeholder matter, and unchanged: a tracked `insertParagraph('After')` marks the new paragraph's mark, where Word
  marks the mark before it (check 63's 36, check 64's 27; filed as plutext/docx4j-core-ts#4);
- Word merges runs where this package leaves two (check 63's 18), and orders `w:sdtPr`'s children differently in a control
  it makes;
- the shim's `getOoxml` of a region writes an `xsi:type` on a body-level `w:customXmlDelRange` marker. The saved part
  doesn't; this was found here and not changed.

**Tests:** `placeholders.test.mjs` has 25 tests. The shim's runs are held to Word's (`WORD_RUN`, `WORD_RUN_64`,
`WORD_RUN_65`), and the pinned runs from before are gone. New tests cover:
- D3's markup, accepted and rejected;
- D6's level;
- D7's nodes in both forms;
- D8's setter, binding and made controls;
- D9's glossary: made, added to, and left untouched.

Moved with them:
- `customxml.test.mjs`: D8;
- `readers.test.mjs`: check 58's `placeholderText` reads `null`, and a bare-form write keeps the style;
- `ranges.test.mjs`: check 53's `placeholderText` agrees now;
- `tracking.test.mjs`: a paragraph's tracked Replace writes the insertion first;
- `fields-equations.test.mjs`: section 62.2's refusal goes.

### 63.13 Check 67 written: checks 58 and 63 disagree on the bare form's look (2026-10-25)

docx4j-python, porting section 63.12 (its CR-019), found two of Word's runs at odds on D2 (a). Checks 58 (cases 20 to 22)
and 63 (cases 1, 2 and 14) gave a control in the bare form the same untracked `insertText`, `'Replace'` and `'End'`, into a
block control and a run-level one:
- the same markup: `w:showingPlcHdr`, no `w:placeholder`, no glossary, one run in the Placeholder Text style;
- the same Placeholder Text definition and the same settings part;
- Word 365 16.0.20326.20232.

Word's saves, read here:
- **check 58** (`check58/58-measures-word365.docx`): `c58-20`, `c58-21` and `c58-22` each hold one plain run,
  `<w:r><w:t>FILL20</w:t></w:r>`;
- **check 63** (`check63/63-run-word365.docx`): `c63-1` keeps `<w:rStyle w:val="PlaceholderText"/>`, and `c63-2` and
  `c63-14` keep it with `<w:color w:val="auto"/>`.

D2 (a) was decided on check 63 alone, so this package now writes the second. One test held check 58's answer: CR-012
section 18's test in `readers.test.mjs`, which asserted that the text loses the style. Section 63.12 turned it to check 63's
answer without noticing that it was Word's own measurement, which was a mistake. Nothing here pins check 58's markup now;
the shim's comparison of check 58 reads text only.

**What differs between the two runs:**
- **tracking:** check 63 set `changeTrackingMode` to `'Off'` before each write, in the same `Word.run`, and after it;
  check 58 never touched it;
- **the view:** check 63 ran in Simple Markup, and check 58's writes in All Markup;
- **the lookup:** check 63 found the control in `body.getContentControls()` by tag; check 58 used
  `body.contentControls.getByTag(tag).getFirst()`;
- **the file:** check 63's held a custom XML part bound to twelve controls; check 58's held tracked changes, a numbering
  part and other styles;
- **the order:** check 58's writes came after accepting and rejecting changes in other regions.

**Check 67** (`test/fixtures/check67/`; the share's `__tmp/67/`; `test/README.md` check 67 has the steps):
- three files that differ only in what else they hold: nothing (67a), a custom XML part and a bound control left alone
  (67b), tracked changes by another author (67c);
- in each, check 58's three writes, through each lookup, in four phases. Simple Markup and All Markup with tracking never
  touched run first, since setting it may last for the session; All Markup and Simple Markup with it set `'Off'` follow.

The snippet's page keeps all five steps in one box, copied once per file.

Through the shim every case gives D2 (a) (`placeholders.test.mjs`). The run decides whether D2 (a) stands, is narrowed to
the conditions that give it, or changes to check 58's answer, as D2's option (b) would have it. Not run yet.

### 63.14 Check 67's run (2026-10-25)

Jason ran check 67 in Word 365 16.0.20326.20232 (PC); no file gave a problem on opening. Where the results are:
- the JSONs: `fixtures/check67/67a-plain-word365.json`, `67b-custom-xml-word365.json` and `67c-revisions-word365.json`, each
  holding all five steps;
- Word's saves, as opened and after the run, for each file: `test/check67/`, with a SHA-1 manifest.

**Every write is a plain run.** All 72 writes give the same answer:
- the text `FILL<n>` takes the placeholder's place, the flag is cleared, and Office JS refused none;
- the run has no Placeholder Text style and no `w:color auto`;
- that holds in Office JS's OOXML after each write and in Word's save.

It holds across all three files, all four phases and both lookups. It is check 58's answer, and Word's form's (check 64).
Phase 4 of 67b gave check 63's tracking, view and lookup, in a file holding a custom XML part bound to a control, and its
writes are plain too. So none of the four differences section 63.13 listed explains check 63.

**What check 63's run had that no other has.** Both of Word's saves of check 63's file carry `<w:formsDesign/>` in their
settings part. The file Word opened didn't (`check63Bytes`), so Word wrote it in that session. The schema calls it
"Structured Document Tag Placeholder Text Should be Resaved".
- None of the saves of checks 58, 64, 66 or 67 carries it, nor 65a's; of 65b's, only the run's does.
- Word writes it while Developer > Design Mode is on, as Jason confirmed (below). In that mode, typing into a control edits
  its placeholder text.
- It would fit check 63's oddities: the style kept, `insertParagraph` leaving the flag on, and the bound nodes left empty
  and lost on reopening.
- 65b's run, whose save carries it, gave check 64's answers in Word's form, so in that form it changed nothing measured. It
  may also have been switched on after the run, at the typing step.

**What this means for section 63.** D2 (a) followed check 63, and against it stand 75 writes in four files (check 58's 3,
check 67's 72), each plain. The rest of what section 63 decided for the bare form also comes from check 63 alone:
- D1: the control's `insertParagraph` leaves the flag on;
- D5: tracked, the insertion, then the placeholder's deletion, with `w:rPrChange`;
- D3: a Replace or delete over the whole control takes it;
- D6: Word saved a block control run-level beside an inserted paragraph;
- D7: Word left the bound nodes empty.

Word's form (checks 64 to 66) isn't affected.

**Confirmed** (Jason, 2026-10-25): "I guess Word added `<w:formsDesign/>` in response to my Developer > Design Mode
click, which allows me to see the content controls easily."
- Design Mode was on for the whole of check 63's run: the save before anything was written carries the flag, as does the
  one after.
- So check 63's bare-form answers are Design Mode's, where typing into a control edits its placeholder.
- `test/README.md`'s instructions now say to keep Design Mode off while a check writes into controls.

**Proposed** (for Jason's word):
- **D2, revised to (b), for the bare form:** text written into a control showing its placeholder is plain, as in Word's
  form. *Recommended*, on 75 writes in four files.
- **Check 63 again, with Design Mode off** (the same file and snippet; Jason first confirms Developer > Design Mode is off),
  to measure D1, D3, D5, D6 and D7 in the bare form afresh. *Recommended* before changing anything else.
  - If the run gives Word's form's answers throughout, the bare form follows Word's form everywhere. D7's bare-form
    departure then becomes Word's behaviour.
  - Optionally a second copy with Design Mode on, to confirm the cause.
- **Until then the code stays as implemented** (section 63.12), so that D2 and the others change together, once.

**This package** (the shim) differs from Word in all 72 writes, by the style alone (`placeholders.test.mjs`): the text,
the control's reads and what each write returned agree. Check 58's save of cases 20 to 22 is pinned there now too.

### 63.15 Check 63 again, with Design Mode off (set up 2026-10-25)

Jason: "yes, commit and set up check 63 again" (check 67 committed in `2bafbcb`). The run uses the same file and snippet,
unchanged on the share in `__tmp/63/`: the file is part for part `check63Bytes`'s, without `w:formsDesign`, and the snippet
is the repository's. This time Developer > Design Mode is off, checked before the file is opened. `test/README.md` check
63, run 2, has the steps; its results and saves go under new names (`result-run2-*.txt`, `63-run2-*-word365.docx`).

It measures afresh every answer of section 63 that rests on the bare form:
- D2: the style;
- D1: `insertParagraph`'s flag;
- D5: the tracked markup;
- D3: a control taken whole;
- D6: the level beside a block control;
- D7: the bound nodes.

**What it decides:**
- If every write gives Word's form's answer (check 64's), the bare form follows Word's form throughout. D2 becomes (b), D1
  and D5 lose their bare-form branches, and D7's departure becomes Word's behaviour.
- Where it still differs from Word's form, that difference is the bare form's own, and stays.

The code stays as `020c039` until the run is recorded; then section 63's bare form changes once. Not run yet.

### 63.16 Check 63's run 2, with Design Mode off (2026-10-25)

Jason ran check 63 again in Word 365 16.0.20326.20232 (PC) with Developer > Design Mode off. Neither the file nor Word's
saves gave a problem on opening. Where the results are:
- the JSONs: `fixtures/check63/63-placeholders-word365-run2-report.json` and `-run2-run.json`;
- Word's saves: `test/check63/63-run2-opened-word365.docx` and `63-run2-word365.docx`, added to the manifest. Neither
  carries `w:formsDesign`.

Reopened (Jason's screenshots), the bound controls show their writes: `NEW21` to `NEW25` and `NEW47` to `NEW51`. Run 1's
showed them empty. Cases 26 and 52 show `NEW26` and `NEW52`.

**The bare form gives Word's form's answers** (check 64's), case for case. Read as it opened, the file reads as in run 1.
- **A write into the control** (1, 2, 4, 5, 7 to 9, 13 to 16, 21 to 25) is plain, and the flag is cleared: no Placeholder
  Text style and no `w:color auto`. Run 1 kept the style.
- **Tracked** (27, 28, 30, 31, 33 to 35, 39 to 42, 47 to 51), only the insertion is recorded and the placeholder goes
  unmarked. Run 1 put the placeholder in a `w:del`, with `w:rPrChange`.
- **The control's `insertParagraph`** (3, 29) clears the flag. The placeholder's paragraph is left empty, and the new
  paragraph follows it. Run 1 put the text in the placeholder's paragraph and left the flag on.
- **Every bound node holds its write** (21 to 25, 47 to 51), in Office JS's read and in Word's save, and the controls show
  the writes on reopening. Run 1's nodes stayed empty.

**What is the bare form's own:**
- **A control's `Content` deleted** (6, 17, 32, 43) keeps the control and its flag, over a run of five spaces. That is
  Word's filler for an emptied control, also seen in check 52's cases 13 and 26. Tracked or not, nothing is marked. Run 1
  left no filler and, tracked, marked the placeholder deleted. In Word's form an emptied control shows its entry again
  (check 66's case 3).
- **A Replace or delete over the whole control takes it** (12, 18 to 20, 26 untracked; 38, 44 to 46, 52 tracked), as in run 1.
  Tracked, the control sits between Word's `w:customXmlDelRange` markers, as before, but nothing inside is marked deleted
  and the flag is gone. A block control keeps its paragraph, emptied (38). Run 1 kept the flag and put the placeholder in a
  `w:del`.
- **A paragraph inserted beside a block control's only paragraph** (10, 11, 36, 37) goes outside it, and Word saves the
  control run-level, as in run 1.

**Design Mode on the file as opened** (Jason, the same day). In `63-placeholders.docx`, turning Design Mode on and then
trying to turn it off gave: "Word cannot turn off design mode because placeholder text in a content control contains
invalid items. Placeholder text cannot contain items such as floating objects, revision marks, or content controls. Remove
these items from the placeholder text and try again." Word highlighted control 53 (Jason's screenshot): the run-level
control showing its placeholder over an empty `w:sdtContent`. This package leaves that state after a run-level control's
`Content` delete in the bare form, as it did before section 63.12. Word's run fills the same control with five spaces (case
17), so D10 (a) would stop this package writing a control Word can't leave Design Mode over. Whether case 54, the block
control over an empty paragraph, would also be refused isn't known: Word named the first it found.

**This package** follows run 1 (section 63.12), and differs from run 2 in 31 writes (`placeholders.test.mjs`).

**Proposed** (for Jason's word), section 63's bare form revised to run 2:
- **D1:** the control's `insertParagraph` clears the flag in both forms. The placeholder's paragraph is left empty, and
  the new paragraph follows it. *As Word.*
- **D2: (b).** The text is plain in both forms. *As Word* (run 2, checks 58 and 67).
- **D3:** a Replace or delete over the whole control takes it, as implemented. Tracked: Word's markers, the placeholder
  gone unmarked, the flag cleared, the insertion first. *As Word.*
- **D5:** tracked, only the insertion is recorded, in both forms. *As Word.*
- **D7:** every write reaches the node in both forms. It is Word's behaviour now, not a departure, and the code needs no
  change.
- **D10, new:** a `Content` delete of a control in the bare form, showing its placeholder or holding text, keeps the
  control, and its flag goes on over a run of five spaces. Nothing is marked under tracking. In Word's form the control
  shows its entry, as implemented.
  - *Recommended: (a), as Word.* The spaces read as no text while the flag is on (CR-012 section 18). It also stops this
    package writing the empty run-level placeholder Word refused to leave Design Mode over (control 53, above).
  - (b) would give the control Word's default entry instead (D8), which Word didn't do for the bare form.
- **D4, D6 (b), D8 and D9** unchanged.

With these the form matters only to what a control shows and reads when it holds nothing: in Word's form its entry, and
`placeholderText` the entry's text; in the bare form the runs it holds, or five spaces, and `null`. Writes are the same in
both. The code changes once (section 63.17), and the shim's run is then held to run 2.

**Decided 2026-10-25** (Jason: "section 63 decisions as recommended, including (b) for D2"): D1, D2 (b), D3's tracked
markup, D5 and D10 (a), as section 63.16 proposed; D7 needs no change; D4, D6 (b), D8 and D9 stand.

### 63.17 Implemented: the bare form as Word's form (2026-10-25)

Section 63.12's bare form, which followed run 1 in Design Mode, now follows run 2. Through the Word shim, check 63 gives
run 2's answers in every write. Before, it differed in 31: run 1's answers came of Design Mode. Check 67 gives Word's
answer in all 72 writes; before, it differed in all of them, by the style.

**What changed:**
- **Writes (D1, D2 (b), D5).** `ContentControl.writePlaceholder` is one rule for both forms. The placeholder's runs go
  untracked, the text is plain, and under tracking only the insertion is recorded. The control's `insertParagraph`
  clears the flag in both forms, the placeholder's paragraph left empty and the new paragraph after it. Section 63.12's
  bare-form look is gone: the Placeholder Text style kept, `w:color auto` at an end, and the `w:rPrChange` and `w:del` under
  tracking (`dressAsPlaceholder`, and the `colour` and `keepFlag` options on the routes).
- **D3 tracked.** A control taken whole under tracking stands between Word's markers with nothing inside marked deleted,
  its placeholder gone and its flag cleared (`markWholeDeleted`). Rejected, the control comes back empty, without the
  flag, as Word's markup implies; that is unmeasured.
- **D10.** A 'Content' delete of a control in the bare form keeps the control with its flag on over a run of five spaces,
  in the control's own run properties (`showFiller`):
  - for a control showing its placeholder, at once, nothing marked under tracking;
  - for one holding text, when an untracked delete leaves it empty (`showEmptied`, beside Word's form's entry).

  Check 52's case 13 now has the filler. Word's is bold, since Word also gave that control bold `w:sdtPr/w:rPr` taken
  from the text it deleted, which isn't followed (`ranges.test.mjs`).
- **D7.** Unchanged. Every write into a bound control writes its node, which is now Word's behaviour in both forms.

**Tests:**
- `placeholders.test.mjs`: the shim's run of check 63 is held to run 2 (`WORD_RUN2`), and its 31 differences from run 1
  are listed. Check 67's runs are held to Word's. The D3 test pins run 2's tracked markup and D10's filler.
- `readers.test.mjs`: check 58's write is plain again, as Word's was (section 63.13).
- `ranges.test.mjs`: check 52's case 13 now carries the filler.

**For the other ports:** docx4j-python's port already writes check 58's plain look; the rest of 63.16 applies to it as here.

### 63.18 A placeholder shows its entry's content; a missing entry gives way to Word's default (2026-10-25)

docx4j's CR-063, reviewed here (section 63.17's follow-up), settled two points differently from section 63.12; docx4j-25
recorded the review in its section 11 (`b3dc288fb`). Asked which was right and whether it was measured, the answer
given was:
- the first was measured once and favours docx4j;
- the second is unmeasured, and Word does neither.

Jason: "ok do it", aligning this package with docx4j on both.

**1. What a control showing its placeholder holds: a copy of the entry's content.** Section 63.12 wrote the entry's text
as one run in the Placeholder Text style. Now `showPlaceholder` copies each of the entry's paragraphs' run-level content,
every run as the glossary holds it, with the control's own `w:sdtPr/w:rPr` applied over the run's own properties.
- A block control takes every paragraph, but a bound one only the first (section 61); a run-level control takes the first
  paragraph's.
- The entry's paragraph properties stay in the glossary, whose styles they name. The control's own paragraph keeps its
  properties, and the entry's further paragraphs take a copy of them.

The measurement is check 65's 65b, case 9. As built, its entry's run named Placeholder Text, but its glossary had no
styles part defining it. Word dropped the undefined style when it read the glossary: its save shows the entries without
it. The control Word made from the entry then showed the text unstyled. So Word copies the entry as it holds it, and
doesn't apply the style itself. When this was put to Jason it was described as an entry that "had lost the style"; the
style was lost in Word's reading, not in the file.

This package doesn't drop a style a glossary doesn't define, so case 9 still differs (`placeholders.test.mjs`). Where this
package writes the glossary, its styles part holds Placeholder Text (D9), and the two rules give the same markup.

**2. A text control naming an entry the glossary lacks is given Word's default entry** when it shows its placeholder (the
binding pass's empty value, an emptied control in Word's form). It is made to name `DefaultPlaceholder_-1854013440`, the
default entry is written where the glossary lacks it, and nothing is written under the missing name.

Word's default entry is its text controls' (untyped, rich text, plain text). A control of another kind naming a missing
entry keeps the name: an empty bound value leaves it docx4j's run, and emptied it shows Word's filler
(`showsWordsFormPlaceholder`).
- Section 63.12 kept the name and wrote an entry under it, with the default text.
- Word does neither: its save drops such a reference, leaving the bare form (check 65).
- This is a choice, docx4j's: a control Word makes itself names the default entry, and no text goes under a name it
  didn't come from.
- Until the glossary has been read (`getBody`, `Word.run`), an entry it holds would read as missing, so the name is kept
  and Word's default text shown.

**docx4j's implementation** (CR-063 phases 1 and 2, `5f5e53921` on `VERSION_17_3_5`, docx4j-25, 2026-10-25) was checked
against this before it was committed here, and agreed on three details first written the other way here:
- the control's run properties over the entry run's own, docx4j's `createPlaceholder` rule (the run's had won here);
- the further paragraphs' copy of the control's paragraph's properties;
- the default entry for text controls only.

None of the three is measured in Word; they are the two ports agreeing.

Where docx4j still differs:
- it writes the entries during binding, where this package writes them on save, with the same result;
- it gives the default entry check 34's `w:guid`, where this package gives a new one;
- it has a configurable placeholder run, which this package lacks.

Its `placeholder.xml` now reads Word 365's "Click or tap here to enter text." (its D5). This package's `PLACEHOLDER_TEXT`,
for a control of another kind naming no entry, still reads "Click here to enter text.".

**Unmeasured:** an entry of several paragraphs, or with other formatting; how Word combines an entry with a control's own
run properties; and what Office JS reads as the text of a control showing a placeholder of several paragraphs (here
`'\r'`, the mark between them).

**Tests** (`placeholders.test.mjs`):
- an entry of two paragraphs and two runs copied into a block control and a run-level one, the control's colour and its
  bold off over the entry's, and the control's paragraph properties on both paragraphs;
- a missing entry replaced by the default, nothing written under it, and the name kept while the glossary is unread;
- a date control naming a missing entry keeping it.

### 63.19 Check 68 written: the run properties a write into a placeholder takes (2026-10-25)

Jason: "commit then write check 68" (section 63.18 committed as `aefc41f`), on docx4j-python's request. Two rules have
never been measured.
- **What a write into a bare-form placeholder takes from its run.** Since section 63.17 this package writes the text
  plain. docx4j-python's port gives it the first placeholder run's properties with the style dropped. Every placeholder
  measured carried the style alone, so the two agree on every case Word has run; they would differ on a run carrying more,
  as docx4j's binder writes one under a control's `w:sdtPr/w:rPr`. docx4j-python's user: "Measure; keep ours meanwhile".
- **What a control's own run properties do.** This package leaves them out of what a write puts in. Section 63.18 puts
  them over an entry's runs when a control shows its placeholder, as docx4j does.

**Check 68** (`test/fixtures/check68/`; the share's `__tmp/68/`; `test/README.md` check 68 has the steps). One file, with
Developer > Design Mode off throughout. The placeholder run or entry carries italic and the control bold, so each property
in a result shows its source.
- **The bare form**, written by `insertText` with `'Replace'` and `'End'`, block-level and run-level:
  - the run italic, with no control properties (1 to 4);
  - the run plain, the control bold (5 to 8);
  - the run bold and the control bold, as docx4j's binder writes them (9 to 12).
- **Word's form**, the control bold (13 to 20): its content Word's copy of the default entry (13 to 16), or this package's
  since section 63.18 (17 to 20).
- **An emptied Word's-form control**, bold, holding a bold value, its content deleted (21 to 24): the default entry (21,
  22), or one in italic (23, 24). Does the entry Word brings back take the control's bold?

**Through the shim:** every write is a plain run, the control's bold left out too. Each emptied control shows its entry
with the control's bold over it, the italic entry still italic (`placeholders.test.mjs`).

**What it decides:**
- the bare form's rule, this package's or docx4j-python's;
- whether a write takes a control's own run properties;
- section 63.18's precedence between the control's properties and the entry's.

Not run yet.

### 63.20 Check 68's run (2026-10-25)

Jason ran check 68 in Word 365 16.0.20326.20232 (PC) with Developer > Design Mode off; neither save carries
`w:formsDesign`, and no file gave a problem on opening. Where the results are:
- the JSONs: `fixtures/check68/68-placeholder-run-properties-word365-report.json` and `-run.json`;
- Word's saves: `test/check68/`, with a SHA-1 manifest.

Office JS refused nothing. Jason: "cases 5 to 20 show bold; placeholders in 21 to 24 do NOT".

**A write into a control showing its placeholder takes the control's own run properties, and nothing of the
placeholder's.** This holds in Office JS's OOXML and in Word's save alike, for `'Replace'` and `'End'`, at block level and
run level, in both forms:
- **1 to 4** (the bare form, the placeholder in Placeholder Text and italic, the control with no run properties): a
  plain run. The placeholder's italic isn't taken, so docx4j-python's rule (the run's properties, the style dropped) isn't
  Word's.
- **5 to 12** (the bare form, the control bold, its placeholder plain or bold): a bold run, from the control.
- **13 to 20** (Word's form, the control bold): a bold run. This package's plain run isn't Word's here.

**A placeholder Word brings back is its entry as the glossary holds it, with the control's run properties not over it.**
- **21 to 24:** each bold control, holding a bold value, emptied, shows its entry in the entry's own look: the default
  entry in Placeholder Text, the custom one in Placeholder Text and italic, no bold.
- The control's `w:sdtPr/w:rPr` bold stays in its properties.

Section 63.18's order, the control's properties over the entry's runs, isn't Word's, and nor is docx4j's
(`createPlaceholder`'s, CR-063's D2).

**The case for the five-space filler (D10)** is unchanged: check 52's filler took run properties Word gave the control,
which fits text typed into an emptied control taking the control's properties.

**This package** (the shim) differs in 20 of the 24 cases (`placeholders.test.mjs`):
- in 5 to 20 it writes the text plain, where Word's takes the control's bold;
- in 21 to 24 it puts the control's bold over the entry.

**Proposed** (for Jason's word):
- **D11, new: a write into a control showing its placeholder takes the control's own run properties** (a copy of its
  `w:sdtPr/w:rPr`), and nothing of the placeholder's, in both forms. *As Word.* It covers every route, as section 63.17's
  rule does. A write into an empty control not showing a placeholder is unmeasured, and stays as it is.
- **Section 63.18 revised: a placeholder shown from an entry is a copy of the entry's content as the glossary holds it**,
  the control's run properties not applied. *As Word.* The rest of 63.18 stands: the entry's content copied, the further
  paragraphs taking the control's paragraph properties, a missing entry giving way to Word's default. docx4j-25 and
  docx4j-python are told.
- **Unchanged:** docx4j's own run for a control of another kind naming no entry, Placeholder Text over the control's run
  properties. That form is unmeasured, and Word gives such kinds entries of their own (CR-063's proposed D8).

**Decided 2026-10-25** (Jason: "decisions accepted"): D11, and section 63.18 revised, as proposed.

### 63.21 Implemented: a write takes the control's run properties; an entry is shown as the glossary holds it (2026-10-25)

- **D11.** `ContentControl.writePlaceholder`, every route's write into a control showing its placeholder, gives each run
  the write leaves in the control a copy of the control's `w:sdtPr/w:rPr`. Where the control has none, the text stays
  plain, the placeholder's properties not taken.
- **Section 63.18 revised.** `entryContentOf` copies an entry's runs as the glossary holds them, the control's run
  properties no longer over them. Two writes of placeholder text follow suit: the `placeholderText` setter, and the
  default text shown where no glossary is read. Each writes the entry's run as the glossary will hold it, Placeholder
  Text alone, where they had put the control's run properties under it.
- **Unchanged:**
  - the five-space filler (D10), which takes the control's run properties;
  - docx4j's run for a control of another kind naming no entry, the Placeholder Text style over the control's run
    properties (unmeasured);
  - a write into an empty control not showing a placeholder (unmeasured).

Through the shim check 68 gives Word's answer in all 24 cases; it differed in 20. Checks 63 (run 2), 64 to 67 are as
before, since their controls have no run properties of their own. `placeholders.test.mjs` holds the shim to check 68, and
63.18's test now shows an entry in its own look under a control whose properties differ.

### 63.22 Word's default entry for each kind of control (2026-10-25)

Jason made one control of each kind from Word 365's Developer tab and saved it as `placeholders.docx` on the share,
"for what Word does", to be told to docx4j. The file is kept here as
`test/placeholder-defaults/placeholders-word365.docx`, SHA-1 `9cd6fb70…`, in a manifest. Its settings carry
`w:formsDesign`, so Design Mode was on at the save, which bears on edits into a placeholder, not on what Word makes.

Each control Word made names its kind's entry in `w:placeholder`, with `w:showingPlcHdr`. Each entry is in the glossary
with the default entry's `w:docPartPr` and a `w:guid` of its own, its body one run in Placeholder Text:

| Kind | Entry | Text |
|---|---|---|
| rich text, plain text | `DefaultPlaceholder_-1854013440` | Click or tap here to enter text. |
| date picker | `DefaultPlaceholder_-1854013437` | Click or tap to enter a date. |
| drop-down list, combo box | `DefaultPlaceholder_-1854013438` | Choose an item. |
| building block gallery (`w:docPartList`) | `DefaultPlaceholder_-1854013436` | Choose a building block. |
| repeating section item | `DefaultPlaceholder_-1854013435` | Enter any content that you want to repeat, … |

- A picture has the flag over a stock picture and no entry.
- A check box and a repeating section have neither.
- Word gave each list control a first `w:listItem` of value "Choose an item.".
- `-1854013439` is absent; the group, citation, equation, bibliography and `w:docPartObj` kinds weren't made.

docx4j-25 read the file the same way, and docx4j's CR-063 took it as its D8. Jason decided it there ("D8 we go (a)",
2026-10-25), and docx4j implemented it as its phase 4. This package follows, so the ports agree (committed as
`b12e0c5`).

**What changes:**
- `DEFAULT_ENTRIES` and `defaultEntryFor` (`placeholders.mts`), and `ContentControl.defaultPlaceholderEntry`, give a
  control its kind's default.
- **Where a default is given:** a control naming no entry, or one the glossary lacks, is given its kind's default
  wherever it shows its placeholder. Until now only the text kinds got one.
  - That covers the binding pass's empty value (`showsWordsFormPlaceholder`), a control emptied in Word's form, and
    `insertContentControl` on an empty range, which now also makes a date picker, drop-down list or combo box show its
    default.
  - The entry is written into the glossary on save, where it lacks it.
- **The setter:** `placeholderText` set to the kind's default text, or to '', names the kind's default entry.
- **A kind Word gives no entry** (a picture, a check box, the unmeasured kinds), naming none, shows docx4j's run with no
  reference, as before. One naming a missing entry keeps the name.
- **Not done:** the list controls' first `w:listItem` isn't emulated (as docx4j), and the building block and repeating
  section kinds aren't given a placeholder when made.
- **D5, as docx4j:** `PLACEHOLDER_TEXT`, docx4j's run's text, is Word 365's "Click or tap here to enter text.", where it
  was Word 2010's "Click here to enter text.". It now shows only for a kind Word gives no entry.

**One difference from docx4j left:** docx4j gives each default entry the `w:guid` from `placeholders.docx`; this package
gives each a new one.

**docx4j, later the same day** (docx4j-25): Jason decided docx4j's D9 (a) ("D9 choose (a)"), section 63.21's rule.
docx4j's `PlaceholderEntries.contentOf` copies an entry's runs as the glossary holds them, the control's `w:sdtPr/w:rPr`
not applied (`da086de48`), so the ports show the same entry again. CR-063's phases 1, 2 and 4 (`5f5e53921`, `a620420c8`,
`8f23096be`, `da086de48`) are pushed on `VERSION_17_3_5`.

**The `w:guid`, from Word's own files here:** Word gives the default entry a GUID of the document's own. The text kinds'
entry, `DefaultPlaceholder_-1854013440`, has seven GUIDs across the Word-made files under `test/` that don't descend from
one another:
- `placeholders-word365.docx`'s `{F8BBB6E8-…}`;
- check 65a's run's `{343D98B3-…}`, which Word added to the glossary during that run;
- check 54's `{79174DFF-…}`;
- `cr043-tracked.docx`'s `{0CDD09DC-…}`;
- check 34c's `{87FA7ABE-…}` and 34a's `{7D21F9BC-…}`;
- check 35a's (Word 15) `{C06A88E4-…}`.

Where a file already holds one (34a's, carried into checks 64 to 66 and 68), Word's runs and saves keep it. Where Word adds an
entry to a glossary, the GUID is new to the file, as 65a's is. So the new GUID here is Word's behaviour, and
docx4j's single GUID, the same in every document it writes, isn't. Nothing measured shows the difference mattering: no
check has copied content between two documents holding the same GUID. docx4j-25 was told, and agreed: the fixed GUIDs
were its unmeasured choice. docx4j now gives every entry it adds a new GUID (`PlaceholderEntries.newGuid`; an entry the
glossary holds keeps its own), recorded as its CR-063 section 16 (`adf0201e1` on `VERSION_17_3_5`, local until Jason says push). With that
the ports agree on the entries entirely.

**Tests** (`placeholders.test.mjs`):
- the table held to Word's file, control by control;
- a date picker, the lists, a plain-text control and a check box made, the date picker emptied after a write, and the
  glossary on save;
- a picture showing docx4j's run;
- a date picker naming a missing entry given its own default.

### 63.23 Check 69 written: where a paragraph's End is (2026-10-25)

docx4j-python's CR-019 Phase C found a defect in its own port. When a paragraph ends in a run-level control showing its
placeholder, a write at the paragraph's End extended the last run it walked past. That was the placeholder's run, so the
text went inside the control, after the prompt, with the flag still on. Under D4 the placeholder has no width, so no
reader saw the text. docx4j-python proposed putting it after the control instead, and asked what this package does.

**This package**, probed at `b12e0c5` through the API and the Word shim, writes the text on the end of the last run with
width. It does so for the paragraph's `insertText('End')`, its `getRange('End')`'s `insertText` at every location, and
`Body.insertText('End')`, in both forms. So the text lands before the control, which is left showing its placeholder.
Every reader reads the text, but Word would draw it before the prompt. The rule isn't special to placeholders:
- whatever has no width after the last run with width stays after the text: a placeholder control, a hidden run, an empty
  control;
- a trailing control holding text takes the text inside it, after its own.

So the ports differ at a trailing hidden run as well: docx4j-python writes after it, this package before it. Nothing is
measured. Jason: "yes, check 69". docx4j-python's user, there: "Leave it for check 69" and "Run 69; 0.2.0 waits"
(docx4j-python CR-019 section 13.4, `043a4d1`). Both ports follow the answer, docx4j-python as its CR-019 Phase D.

**Check 69** (`test/README.md` check 69, `fixtures/check69/`) has 49 cases:
- **Shapes:** paragraphs ending in a placeholder control in Word's form and in the bare form, a hidden run, a control
  holding text, and nothing more (the baseline); and a paragraph that is a placeholder control alone.
- **Routes:** each shape is written at its End by eight routes: the paragraph's `insertText('End')`, its `getRange('End')`
  at the five locations, its `getRange('Content')`'s `'End'`, and a one-cell table's cell body's `insertText('End')`.
- **The document body:** the last case is the document body's `insertText('End')` on a Word's-form paragraph, the
  document's last.

Office JS's readers can't show where the text went, since a placeholder and a hidden run read as nothing, so the region's
OOXML and Word's save say it. Through the shim every route gives this package's rule, pinned in `placeholders.test.mjs`.

**To decide after the run:** where a write at a paragraph's End goes past a placeholder control, a hidden run and a
control holding text; and whether every route agrees.

### 63.24 Check 69's run (2026-10-25)

Jason ran check 69 in Word 365 (16.0.20326.20232, PC), with Developer > Design Mode off and no problem opening the file.
In case 9, `NEW9` shows after "Click or tap here to enter text.", and the prompt still shows. Office JS refused nothing.
The JSONs are beside the build, and Word's two saves are in `test/check69/` with a SHA-1 manifest. Word's save on opening
holds every paragraph as built.

**Word 365's answers.** Every route gives the same answer, with one exception. The routes are the paragraph's
`insertText('End')`, its `getRange('End')` at Before, After, Start, End and Replace, its `getRange('Content')`'s `'End'`,
and a cell's or the document's body `insertText('End')`.
- **The text goes after everything the paragraph holds.** A trailing run-level control isn't entered: `NEW<n>` is a run of
  its own after the `w:sdt`. That holds for:
  - a control showing its placeholder, in Word's form or the bare form (9 to 24, and 49 at the document's end). The
    control keeps its flag and its prompt run as they were, and its text reads `''`;
  - a control holding text (33 to 40). The control still reads `VALUE<n>`;
  - a paragraph that is a placeholder control alone (41 to 48).
- **After a control, the run has no properties** in every case: the placeholder's Placeholder Text isn't taken. In this
  file the run before the control, `TEXT<n>`, has none either. So what Word takes when that run has properties isn't
  measured.
- **After a hidden run, the text is hidden** (25, 26 and 28 to 32). It is written after the hidden run with the run's
  `w:vanish`, merged into it in the region's OOXML and a run of its own in the save. So Office JS's paragraph text reads
  `TEXT<n> ` without it, and the returned range reads `''`.
- **The exception:** the End range's `insertText(…, 'After')` after a hidden run (27) writes a run with no properties,
  after the hidden run, read by both readers.

**This package** differs in 41 of the 49 cases: every case but the plain paragraphs (`placeholders.test.mjs`).
- Before a placeholder control in either form, Word writes after it. The readers read the same, but Word draws the text
  after the prompt.
- Before a hidden run, plain, Word writes after it, hidden. The readers differ in seven cases: this package reads the new
  text, and Word's readers don't.
- Inside a control holding text, Word writes after it, outside. The control's text differs.

**docx4j-python** wrote inside a placeholder control, which no route of Word's does. It proposed after the control, which
Word does. It writes after a trailing hidden run, as Word does, with properties not yet compared.

**Proposed** (for Jason's word):
- **D12: a write at a paragraph's End goes after everything the paragraph holds,** outside a trailing run-level control,
  whatever the control holds. The control is left as it was, and one showing its placeholder keeps it. This applies to
  every route above. *As Word.*
  - What changes: the insertion point at a paragraph's End is after its last item at the paragraph's level, not the end
    of its last run with width.
  - Unmeasured, and kept as they are: a trailing bookmark, comment range or other marker; a tracked deletion; a field; a
    text box; an empty control.
- **D13: the text's run properties.** The written text takes the properties of the paragraph's last run outside a
  control: a hidden run's `w:vanish`, a plain run's nothing.
  - This is the simplest rule that fits every measured case. Measured, it covers runs after a hidden run, and runs after a
    control where the run before it is plain.
  - With a control after a run that has properties, the alternative is a run with no properties; this check can't tell
    the two apart.
  - Recommended: implement D13 as stated. A further check with a bold run before a control would settle it, at the cost
    of a run in Word, and it could follow later.
- **D14: the End range's 'After' writes a run with no properties** (case 27), as Word does. The one measured difference
  is after a hidden run. Elsewhere 'After' does what the other routes do.
- **Hidden text, then:** following D13, a write at End after a hidden run is hidden, and the returned `Range` reads `''`.
  *As Word.* The alternative is a departure: write it visible, which Office JS never does here.

Both ports follow the decision, docx4j-python as its CR-019 Phase D.

### 63.25 Check 70 written: the endings check 69 left (2026-10-25)

Jason: "write a check for endings: trailing bookmark, comment marker, tracked deletion, field or text box". Section 63.24's
D12 leaves those endings as they are, since check 69 didn't measure them. Check 70 (`test/README.md` check 70,
`fixtures/check70/`) asks Word the same question of each, by check 69's routes but the document body's: eight routes,
eight cases a shape, 88 cases in all.
- **The endings asked for:** a bookmark spanning `TEXT<n>` and an empty one after it; a comment's range end and
  reference run; a tracked deletion; a complex and a simple QUOTE field; an inline text box in `mc:AlternateContent`.
- **Two additions:**
  - a tracked insertion, beside the deletion;
  - three shapes that settle section 63.24's D13: a bold run before a placeholder control, a bold run before a control
    holding text, and a plain run before a control holding bold text. After a control, does Word take the properties of
    the last run outside it, give the text none, or take the control's own run's?

**This package** writes on the end of the last run with width by every route (pinned in `placeholders.test.mjs`). So the
text lands:
- inside a spanning bookmark;
- before a point bookmark;
- inside the comment's range;
- before a deletion;
- after an insertion, outside it;
- inside a field's result, in both forms;
- before a text box;
- bold after a bold run, before a control;
- inside a control holding text.

**To decide after the run:** D12's insertion point at each of these endings, and D13.

### 63.26 Check 70's run (2026-10-25)

Jason ran check 70 in Word 365 (16.0.20326.20232, PC), with Design Mode off, All Markup, and no problem opening the file.
`NEW65` and `NEW73` are not bold. Office JS refused nothing. The JSONs are beside the build, and Word's two saves are in
`test/check70/` with a SHA-1 manifest. Word's save on opening holds every paragraph as built, but it writes a `w:fldSimple`
as a complex field.

**Word 365's answers.** Every route gives the same placement at every ending: `NEW<n>` goes after everything the
paragraph holds, as a run of its own at the paragraph's level.
- **Bookmarks:** the text goes after a spanning bookmark's end, outside the bookmark, and after an empty bookmark.
- **Comments:** after the comment's range end and its reference run, outside the range.
- **Revisions:** after a tracked deletion, and after a tracked insertion, outside it and untracked.
- **Fields:** after the field's end, outside its result. That holds for both forms, Word reading the simple one as
  complex.
- **Text boxes:** after the text box.

With check 69 that is every ending measured: the text goes at the end of the paragraph's content.

**The text's run properties:**
- **Plain after a control,** whether the run before the control is bold (65 to 80) or the control's own text is bold
  (81 to 88). So section 63.24's D13 as proposed, the last run outside a control, isn't Word's; its alternative is.
- **Plain after a comment's reference run:** the Comment Reference style isn't taken.
- **Plain after a revision, a field's end and a bookmark,** where the run before them is plain. What Word takes after
  one of them that follows a formatted run isn't measured.
- **After a text box,** `w:noProof`, which Word gave the drawing run on opening, by four routes: the paragraph's End,
  the End range's Before, the Content range's End and the cell body. The End range's After, Start, End and Replace write
  the text plain. After check 69's hidden run, Start, End and Replace took the run's properties, so the routes don't
  split the same way at the two endings. `w:noProof` only stops spelling and grammar checks on the text.

**This package** differs in 80 of the 88 cases, in where it writes (`placeholders.test.mjs`). It writes inside the
spanning bookmark, the comment's range and the field's result. It writes before the empty bookmark, the deletion and the
text box. After a bold run, it writes bold, before a control; it writes inside a control holding text. It agrees only at
the tracked insertion, where it already writes after the `w:ins`.

**Proposed** (for Jason's word), revising section 63.24's D12 and D13:
- **D12, extended: a write at a paragraph's End goes at the end of the paragraph's content,** after its last item,
  whatever that is: a run, a run-level control, a bookmark or comment marker, a revision, a field's end, a simple field,
  a text box. It goes into none of them, and writes a run of its own where the last item isn't a plain run it can extend.
  This covers every route. *As Word*, at every ending checks 69 and 70 measured.
- **D13, revised: the text takes the properties of the paragraph's last item when that is a run holding text** (check
  69's hidden run: hidden). Otherwise it takes none: after a control, a comment's reference, a field's end, a revision, a
  marker or a text box.
  - *As Word* in every measured case but four.
  - **The four:** after a text box, by four routes, Word gives the text the drawing run's `w:noProof`. Leaving that out
    is a departure that can't be seen, since the flag only turns off proofing. Recommended over copying Word's route
    split, which goes the other way after a hidden run.
  - **Unmeasured:** a formatted run before a marker, revision or field. The text is plain there by this rule.
- **D14 stands:** the End range's 'After' writes a run with no properties (cases 27 and 59). *As Word.*
- **Hidden text stands:** after a trailing hidden run the text is hidden, and its `Range` reads `''`. *As Word.*

Both ports follow the decision, docx4j-python as its CR-019 Phase D.

**Decided 2026-10-25** (Jason: "D12: as word; D13:ok; D14: as word"): D12 as extended, D13 as revised (with the
`w:noProof` departure), D14, and hidden text after a hidden run, as proposed.

### 63.27 Implemented: a write at a paragraph's End, as Word writes it (2026-10-25)

`Paragraph.writeAtEnd` implements D12 to D14. It serves every route checks 69 and 70 measured:
- the paragraph's `insertText('End')`;
- its End range (`getRange('End')`), at any location;
- its Content range's End;
- through those, `Body.insertText('End')` and a cell body's.

`Range.writesAtParagraphEnd` routes the ranges. A range is marked by `Paragraph.getRange` (`atEndOf`), and only while it
still ends at its paragraph's end. A range that merely ends there, such as a search hit, writes as before.

- **D12.** The text goes after the paragraph's last item, and into none of the items: not a run-level control, a link, a
  revision, a field, a bookmark's or a comment's markers, or a text box. It goes in a run of its own, or extends the last
  run where it takes that run's properties.
- **D13.** The text takes the last item's run properties where that item is a run holding text. So after a hidden run it
  is hidden, and the returned range reads `''`. After anything else the text has none: Word's `w:noProof` after a text
  box is left out, the decided departure.
- **D14.** The End range's 'After' writes a run with no properties. The Content range's 'After' is taken as its 'End'
  is, with no properties too, since its point is the same; that case is unmeasured.
- **Choices, unmeasured:**
  - Word's proofing marks (`w:proofErr`) aren't items, so a bold misspelt last word still lends its bold.
  - Under tracking, the run is a `w:ins` after everything the paragraph holds. Where this author's own insertion ends
    the paragraph, the text joins it, in its last run's look.
  - A line break makes paragraphs, as every other write does (section 60 E1). Text so broken after a hidden run is
    written visible, since a hidden line would have no offsets to split at.
  - A bound block control holding the paragraph has its node written. A trailing run-level control's node isn't, since
    nothing went into the control.

Through the shim:
- **Check 69:** every case is Word's (it differed in 41 of 49).
- **Check 70:** every case is written where Word wrote it (it differed in 80 of 88). Three things are left, none of them
  placement:
  - Word's All Markup reads a deletion's text, which `Paragraph.text` reads as Word's default view does (check 53);
  - Word reads a `w:fldSimple` as a complex field;
  - the four routes giving `w:noProof` after a text box.
- **Every other check** run through the shim is as before.

`placeholders.test.mjs` also holds the edges the checks don't reach: a trailing link, a proofing mark, a paragraph of
markers, the tracked writes, line breaks, and a search hit's 'After'.

### 63.28 The default entries and the reference's helpers exported, for the editor (2026-10-26)

**Asked by** the editor (its ED-008 section 8.8, item 14). The editor's own placeholders now take Word's form: a
control made at a caret, or a bound control written an empty value. As `showPlaceholder` does, each names its kind's
default entry in `w:placeholder/w:docPart` and shows the entry's text in Placeholder Text. At save, the editor calls
`pkg.glossaryEntries.require(name, text)` for each entry its controls name, so the save writes the glossary (D9). That
works through the public `GlossaryEntries`. But section 63.22's entry table, the kind rule, and the reading and naming of
the reference were in `placeholders.mts`, which the content index didn't re-export, so the editor carries copies of
them until a release exports them.

**Exported** from `model/content/index.mts`, and so from `.` and `./model`, unchanged:
- `DEFAULT_ENTRIES` (with the `DefaultEntry` type), `DEFAULT_PLACEHOLDER_ENTRY` and `DEFAULT_PLACEHOLDER_TEXT`;
- `defaultEntryFor(sdtPr)`: the kind's default entry, undefined for a kind Word gives none;
- `placeholderEntryOf(sdtPr)`: the entry a control's `w:placeholder` names, undefined in the bare form;
- `namePlaceholderEntry(sdtPr, entry)`: names the entry where Word writes it, after `w:id` and before `w:showingPlcHdr`.

**Tests.** `placeholders.test.mjs` checks that both entry points export them. It holds `defaultEntryFor` and
`placeholderEntryOf` to what a control made here reads (`defaultPlaceholderEntry`, `placeholderEntry`), and checks the
reference's place, one reference after a rename. `test/nodenext/consumer.mts` uses them through the package's name.

## 64. Three search defects the editor found in 0.6.0 (2026-10-26)

**Found by** the editor while building its Finder's pass across paragraph marks (its ED-008 section 8.8, item 11) against
0.6.0. It pins the first two as known engine differences until a release agrees. Each was reproduced here before the fix
(Jason: "commit then fix the search defects").

### 64.1 A mark tracked as moved from read as a mark

In `revisions/revisions-word15.docx` (and the editor's `revisions-word2010.docx`), paragraph 16 is the second
paragraph of a move's source. Its runs read as deleted, so `Paragraph.text` is `''`. But its mark, `w:pPr/w:rPr/w:moveFrom`,
read as `\r`, because `markText` and the story layout's `shownInDefaultView` asked for `w:del` alone. So `Body.text`
read `t is.\r\rThe`, `search('^p^p')` found a hit there, and a wildcard search saw two marks. Accept All removes the
paragraph with its mark, and a `w:del` mark reads as nothing in Word's default view (CR-012 section 19, check 58).

**Fixed:** a moved-from mark is shown nowhere the default view's rule applies: `markText`, `Body.text`, a range's text
across paragraphs, and `^p` and wildcard matches. In the original view, Reject All's, a moved-to mark goes the same way
as an inserted mark (`shownInOriginalView`). That is the mirror case: the move's destination is taken away and the
paragraph's runs already read so. Neither is measured in Word; no check holds a moved paragraph's mark. Both follow
the measured `w:del` and `w:ins` rules and the runs' reading. The writers still ask for `w:del` alone (`markDeleted`), so a
tracked delete of a moved-from paragraph still marks its mark deleted. What Word does there isn't measured either.

### 64.2 A cell inside nested row-level controls had no cell

In `invoice2013.docx`, `body.search('?^13?', { matchWildcards: true })` returned `' \r\n\r☒'`. That hit ran from the
last paragraph of a cell, `'   $120   '`, past the table's end, into the empty paragraph after it and on into the next.
That cell's paragraphs read `markText` `\t`, but `parentTableCell` was undefined: `cellOf` looked at most four steps up
from a row for its table. The table's rows are in a Word repeating section, where each row is in an item's
`w:sdt` inside the section's, which is four holders and then the table. So `Range.searchWildcards` grouped the cell's
paragraph with those after the table. The `\r\n` came from the layout's row end, which the hit's range then spanned.
The same fixed depth stopped the cell's row lookup, and `ContentControl.tables` looked eight steps up. The cell context
behind the effective reads (`enclosingCellOf`) had no such limit, so formatting read right.

**Fixed:** the walks find the nearest row, and the nearest table, through any number of holders; only holders stand
between them. Over every fixture, a cell's paragraph whose `parentTableCell` was missing numbered 8 before, all in
`invoice2013.docx`, and none after (2,313 cell paragraphs in 283 files).

### 64.3 A long text's search segmented the whole text

`matchesOf` drops a hit that splits a grapheme cluster (section 32, item 1). It found the clusters by segmenting the
whole text with `Intl.Segmenter` once any code unit at or above U+0300 was in it. One curly apostrophe is enough.
V8's segmenter takes time quadratic in its input's length: 20,000 characters 87 ms, 80,000 6.7 s here (Node 18). A
wildcard search across marks joins every paragraph it may span into one text, which may be the whole body. The
editor's 255-page benchmark (510,000 characters, 9,178 paragraphs) didn't come back in 100 s.

**Fixed:** a control character is a cluster of its own, with a break before and after it (but between CR and LF), and no
segmentation rule looks back past one (UAX #29, GB3 to GB5). So each stretch between controls is segmented on its own, as
the whole text's segmentation has it, and only the stretches a hit's ends fall in, each once. The editor's shape now
takes 234 ms: 9,178 paragraphs, each holding an apostrophe, joined by their marks. One paragraph of 80,000 characters
holding no control is still segmented whole, as before; a paragraph's own search always was.

### 64.4 Tests

- `readers.test.mjs`: the moved paragraphs in both views, `^p^p` and the wildcard across marks; every cell paragraph of
  `invoice2013.docx` finding its cell, and the wildcard search's 9 hits, none across a cell's end or a table's edge.
  Both tests fail on 0.6.0's source.
- `content.test.mjs`: `matchesOf` keeps exactly the spans of one to three code units whose ends the whole text's
  segmentation has as boundaries, in texts holding combining marks, CR LF, regional indicators, emoji sequences and C0
  and C1 controls; and the editor's 510,000-character shape through `matchesOf` and `wildcardMatchesAcross`, within 10 s.
- 1,612 tests pass.

## 65. The measurement setters within Word's storage range (2026-10-26)

**Why.** Word 365 keeps each integer attribute of a paragraph, a run or a table in a field of its binary format's width,
16 bits for these, and reads a value past it wrapped, with no error and no repair. docx4j CR-065's round 2 found it
(`w:ind w:left="7205001"` saved as -3959), and CR-066's round 5 (Jason, 2026-10-26) measured the width and sign per
attribute (CR-066 section 3.1). This package's setters wrote any value: `Paragraph.leftIndent = 400000` wrote
`w:left="8000000"`, which Word opens as 4,608 twips (230.4 pt), and read it back as 400,000. Jason, on the portfolio's
question: "yes, Guard the setters"; and "write check 71".

### 65.1 The rule

A setter that takes a measurement converts it to its attribute's unit, rounded as before. It writes the value only where
Word stores the attribute as written. Otherwise it throws `InvalidArgument`, as Office JS refuses an argument, before
anything changes. The message names the setter, the value, the attribute, the range, and what Word would read
(`withinWord` and `WORD_STORAGE`, `wordRange.mts`). A value that isn't a finite number is refused too. A file's values
are read and kept as written: the guard is at the setters only, as CR-066 recommends (D2, D3).

| Setter | Attribute | Written within | From |
|---|---|---|---|
| `Paragraph.leftIndent`, `rightIndent` | `w:ind/@w:left`, `@w:right` | -32768 to 32767 twips (-1638.4 to 1638.35 pt) | int16, measured: `w:left` by round 5, `w:right` by round 6 (section 65.6) |
| `Paragraph.firstLineIndent` | `w:ind/@w:firstLine`, or `@w:hanging` for a negative | 0 to 32767 twips, and 0 to 32768 hanging | one signed 16-bit field, the binary format's `dxaLeft1`, a hanging indent its negative: inferred, then measured by check 71 (section 65.5) and round 6 (section 65.6) |
| `Paragraph.spaceBefore`, `spaceAfter` | `w:spacing/@w:before`, `@w:after` | 0 to 65534 twips (3276.7 pt) | uint16, measured: `before` by round 5, `after` by round 6 (0xFFFF is written back as -1, so left out); a negative refused, the schema's type being unsigned |
| `Paragraph.lineSpacing` | `w:spacing/@w:line`, `lineRule="exact"` | 1 to 32768 twips | an exact line is stored negated in 16 bits: exact 65535 reads as at least 1, exact 0 as at least 0 |
| `TableCell.width`, `columnWidth` | `w:tcW/@w:w`, dxa or pct | 0 to 32767 | int16, measured under both; a width is never negative |
| `List.setLevelIndents` | the level's `w:ind` | `w:left` as `leftIndent`; the label's indent, relative to it, as `firstLineIndent` (section 65.5) | as those |
| `Font.size` | `w:sz/@w:val` | 0 to 65535 half-points (32767.5 pt) | uint16, measured; Word's UI stops at 1638 pt, its storage doesn't |

The limits are the storage's, not Word's UI's (1638 pt for a font, 22 in for an indent), as the portfolio proposed and
CR-066's D4 settled: a value between the two is kept by Word as written. A picture's size is EMUs, 64 bits, and isn't
held to anything. No other public writer takes a measurement from its caller. `insertTable` and the column edits work
out widths from the page and the table (CR-002 section 42).

### 65.2 Check 71

Round 5 measured Word reading a file. Check 71 measures the other side, what Office JS's setters do when code sets them
past these ranges: refuse (and with what code), clamp, wrap or keep, and what Word's save then holds (`test/README.md`
check 71; `fixtures/check71/`; 96 cases). Written 2026-10-26, not yet run. If Office JS refuses with another code,
or clamps, the shim's answer is to be changed to Word's; if it writes the value, the guard is a departure, kept because
the value would be misread silently. The unmeasured rows (`w:firstLine`, `w:hanging`, `w:after`) are measured by the same run, through Word's save.

### 65.3 With the objects package

Objects CR-016 (objects `db38ce3`, unreleased) adds `WORD_INTEGER_STORAGE` and `wordIntegerReading` to its helpers, from
the same round 5, and its builders throw a `RangeError` past 0 to 32767 twips for widths and 0 to 32767.5 pt for
`applyRunOptions`'s size. This package's table comes first, since it runs on objects 0.5.0. At the range raise
`WORD_STORAGE` should read the objects table, one source for both, where the two agree; any row where they differ is to
be resolved first. `Font.size` refuses before `applyRunOptions` would, with the same limits.

Compared row by row with objects' table at `db38ce3` (objects-ts, 2026-10-26), the storage agrees wherever both
measure: `w:ind` left and right, an exact line, `w:sz`, and `w:tcW`. Where this package's range is narrower than the
storage, that is the setters' policy layered on it, not a disagreement:
- a width is never negative, which objects' builders share;
- `w:before` refuses a negative and leaves out 65535, which Word writes back as -1.

Objects leaves `w:after`, `w:firstLine` and `w:hanging` unmeasured, reporting only outside CR-066's certain range
(-32768 to 65535). So at the raise these keep this package's own bounds until a measurement settles them, check 71's
save or a round 6 of the probe. The `dxaLeft1` inference predicts that a first-line indent of 40000 twips would read as
a hanging indent of 25536, and that a hanging indent of 32768 can be stored. This package's 0 to 32767 is one twip
narrower than that.

### 65.4 Tests

- `measurements.test.mjs`: check 71's file and snippet held to each other. The snippet runs through the Word shim:
  report only changes nothing, and the run writes the 34 values within range and refuses the 62 past it, each target
  left as built. Each setter's ends are held, with the message's attribute, range and Word's reading, and NaN and
  Infinity refused.
- 1,615 tests pass (before check 71's run; section 65.5 has the count after).

### 65.5 Check 71's run (2026-10-26)

Jason ran check 71 in Word 365 (16.0.20326.20232, PC, Design Mode off), and the file opened with no problem. The run's
JSON is `fixtures/check71/71-measurement-setters-word365-run.json`, and Word's save after it is in `check71/` with a
SHA-1 manifest. The report-only box wasn't kept (`result-report.txt` held the snippet's script), but it reads only the
file as built. Word's save holds what the run read, case for case.

**The indent setters and a cell's width wrap.** `leftIndent`, `rightIndent`, `firstLineIndent` and a cell's
`columnWidth` took every value, with no error, and wrote it wrapped in 16 bits, exactly as Word's reader reads a file:
- 1638.4 pt was written as -32768 twips;
- 400000 pt as 4608;
- -1638.45 pt as 32767;
- 3276.8 pt as 0, and for an indent no element at all.

So Word's own API writes a value Word then misreads, and reads it back so: `leftIndent` 400000 reads 230.4.
`firstLineIndent` settles the unmeasured row: a first-line indent and a hanging one share one signed field. 1638.4 pt
was stored as a hanging indent of 32768, 1639 pt as a hanging indent of 32756, and -1638.45 pt as a first-line indent
of 32767, as `dxaLeft1` predicts. `WORD_STORAGE` has the measured rows now: a first-line indent 0 to 32767, a hanging
one 0 to 32768. A negative width was refused with `InvalidArgument`.

**The spacing, line, list and font setters refuse below storage.** Each refused with `InvalidArgument`, and wrote
nothing:
- `spaceBefore`, `spaceAfter` and `lineSpacing` refused every value here: the smallest, 1638 pt, is past Word's 1584
  (22 in), and the rest are larger or negative;
- `setLevelIndents` refused a text indent of 1638 pt and up, and of -1638.4 and -1638.45, but took -1;
- `font.size` took 1638 and refused 1638.5, 1639, 32767.5, 32768, 400000, 0 and -1.

These are Word's UI limits, not its storage. Where exactly each sits is between the values measured: 1584 pt is
likely for spacing and indents, 1 to 1638 pt for a font. `w:after`'s storage stays unmeasured, since Word wrote no value.

**A defect found: `setLevelIndents`' second argument.** Case 86, `setLevelIndents(0, -1, 0)`, wrote
`w:left="-20" w:firstLine="0"`. Office JS documents `bulletNumberPictureIndent` as "the relative indent ... the same as
paragraph first line indent". This package had taken it as the label's absolute position, so `(0, 36, 18)` wrote a
hanging indent of 360 twips where Word writes a first-line indent of 360, and the usual `(0, 36, -18)` a hanging indent
of 1080 where Word writes 360. Fixed: the second argument is the level's first-line indent, negative a hanging indent,
held to the same ranges as `firstLineIndent`. `lists.test.mjs`'s case, which pinned the old reading, now holds Word's.

**Decisions** (proposed 2026-10-26; **decided 2026-10-27 as recommended**, Jason: "CR-002 section 65.5 D1 and D2 as recommended"):

| # | Question | Options | Recommendation |
|---|---|---|---|
| D1 | Where Word's own setter wraps (indents, a cell's width: 27 of the 96 cases) | (a) keep refusing, a departure from Office JS; (b) write the value as Word does, wrapped on reading | (a). Word's setter writes a number its reader misreads, with no error, and reads back a different one. Reproducing that would hide a caller's mistake. An add-in that sets an indent past 22 in on Word gets nonsense, here an error naming the range. |
| D2 | Where Word refuses below storage (spacing, line, list indents, font size: 20 cases this package writes and Word refuses) | (a) refuse at Word's own limits, found by a check 71b of the boundaries (1584 and 1584.05 pt for spacing, line and list indents, 0.5, 1 and 1638 pt for a font, the line rule's minimum); (b) keep the storage limits, accepting more than Office JS does | (a). Word's limits are what an add-in meets, and its error code is already the one used here. Until 71b answers, the storage limits stay, wider than Word's but never misread. |

**Tests.** `measurements.test.mjs` pins Word's run:
- the refused cases, each `InvalidArgument`;
- each value Word wrote, as `WORD_STORAGE` reads it;
- the shared first-line field;
- case 86;
- Word's save held to the run, under its SHA-1 manifest.

It also lists every case where the shim and Word differ: the 27 Word wraps and this package refuses (D1), and the 20
Word refuses and this package writes (D2). Where both write, they write the same twips. 1,617 tests pass.

### 65.6 Round 6 (2026-10-26)

docx4j CR-066's round 6 measured the file side of the attributes round 5 left out. Jason ran it, with 28 saves and
nothing refused (CR-066 section 3.4). For the setters here, it settles every row `WORD_STORAGE` had inferred or
assumed, and moves no bound:
- `w:ind/@w:right` is int16, as `w:left`;
- `w:spacing/@w:after` is uint16, with 0xFFFF written back as -1, as `w:before`;
- `w:firstLine` and `w:hanging` are one int16 field, as check 71 found from the API side. A first-line indent F is
  stored as F and a hanging indent H as -H, then wrapped: a first-line indent of 32768 reads as a hanging indent of
  32768, and a hanging indent of 65535 as a first-line indent of 1.

Every row is measured now. The other attributes round 6 measured (frames, borders, row heights, cell margins, page
margins, columns) have no setter here.

### 65.7 The table moved onto the objects package's (2026-10-27)

Jason: "start CR-002 section 65.3". With objects 0.6.0 the floor (`b19d935`), `WORD_STORAGE`'s rows read the objects
table: each is `row(attribute, unit, typeName, property, policy)`, its bounds `keptRange`'s (`src/model/wordIntegers.mts`,
CR-017 section 7: the range Word keeps as written, derived from the entry's width, sign, shared field, rule and clamps),
narrowed only where the row's policy says why, and its `reads` the objects package's `wordIntegerReading` in the setters'
words. The rows and their bounds are unchanged from section 65.5: `w:ind` left and right -32768 to 32767; a first-line indent
0 to 32767 and a hanging one 0 to 32768; `before` and `after` 0 to 65534 (the table's 0 to 65535, less the 65535 Word's
save writes back as -1, which is the policy, stated); an exact line 1 to 32768; a width 0 to 32767 (the table's int16, a
negative refused); `w:sz` 0 to 65535. Compared row by row at the raise, as section 65.3 asked: no row differs from the
table where both measure, and the two narrowings are the policy. A row whose entry the table lacks, or no longer
measures, fails at module load. `integer-attributes.test.mjs` holds each row within `keptRange` and each narrowing to a
stated reason, and `keptRange` itself to `wordIntegerReading` at every boundary. `measurements.test.mjs` is unchanged but
for one message: `spaceBefore` at 3276.75 pt (65535 twips) now says why it is refused rather than what Word reads (65535,
as written).

### 65.8 D1 and D2 decided; check 71b written (2026-10-27)

Jason: "CR-002 section 65.5 D1 and D2 as recommended". D1 (a): the setters keep refusing the 27 values Word's own indent
and width setters wrap, a departure from Office JS recorded here, since Word's setter writes a number its reader
misreads and reads back another. Nothing to implement: section 65.1's guards are that. D2 (a): the spacing, line, list
and font setters are to refuse at Word's own limits, below storage, once a check 71b finds them; until it runs, the
storage limits stay, wider than Word's but never misread.

**Check 71b** (`test/README.md` check 71b; `fixtures/check71b/build.mjs`, `71b-setter-limits.docx` on the share at
`__tmp/71b/`; written 2026-10-27, not yet run). Check 71 left each limit between two of its values: `spaceBefore`,
`spaceAfter` and `lineSpacing` refused 1638 pt and up and -1, and took nothing between; `setLevelIndents` refused a text
indent of 1638 and -1638.4 and took -1; `font.size` took 1638 and refused 1638.5 and 0. Word's dialogs stop at 22 inches
(1584 pt) for spacing and indents, at 1 to 1638 pt for a font, and at 0.7 pt for an exact line, so the file sets each
setter at and either side of those: 51 cases in check 71's region form, `BEGIN<n> <setter> <value>`, run by check 71's
snippet unchanged (`check71b-script-lab.js` is a copy of check 71's, held equal by the test). `spaceBefore` and
`spaceAfter` at 0, 0.05, 1583.95, 1584, 1584.05, 1584.1, 1585, 1600, 1637.95 and -0.05 pt; `lineSpacing` at 0, 0.05,
0.5, 0.65, 0.7, 0.75, 1, 1583.95, 1584, 1584.05, 1585 and 1637.95; `setLevelIndents(0, value, 0)` at 1583.95, 1584,
1584.05, 1585, 1637.95, -1583.95, -1584, -1584.05, -1585 and -1638.35; `font.size` at 0.5, 0.9, 1, 1.5, 1637.5, 1638,
1638.05, 1638.4 and 1638.45. Through the Word shim today this package refuses three of the 51 (a negative spacing, an
exact line of 0) and writes the rest, as the storage limits say (`measurements.test.mjs`); Word's run decides where D2's
refusals go. When it has run: `WORD_STORAGE`'s rows for these five setters take Word's limits as their policy (`min`, `max`
and `why`, as the 65534 narrowing is), the message naming Word's limit rather than its storage, and the test's expected
refusals move to Word's.

### 65.9 Check 71b's run: D2 implemented (2026-10-27)

Jason ran check 71b in Word 365 (16.0.20326.20232, PC, Design Mode off; "done 71b"). The file opened with no problem.
The report-only and run JSONs are `fixtures/check71b/71b-setter-limits-word365-report.json` and `-run.json`, and Word's
save after the run is in `check71b/` with a SHA-1 manifest. Word refused 25 of the 51 with `InvalidArgument`, wrote the
other 26, and its save holds what the run read, case for case. The limits, each between two values 0.05 pt apart:

| Setter | Word writes | Word refuses | The limit | Written as |
|---|---|---|---|---|
| `spaceBefore`, `spaceAfter` | 0, 0.05, 1583.95, 1584 | 1584.05 and up, -0.05 | 0 to 1584 pt (22 in), 0 to 31680 twips | `w:before="31680"`; `spaceBefore` 0 as nothing, the style already giving 0; `spaceAfter` 0 as `w:after="0"` |
| `lineSpacing` | 0.75, 1, 1583.95, 1584 | 0 to 0.7, 1584.05 and up | 0.75 to 1584 pt, 15 to 31680 twips | `w:line="15" w:lineRule="auto"`: 20 × points, under an **auto** rule |
| `setLevelIndents(0, v, 0)` | 1583.95, -1583.95 | 1584 and up, -1584 and down | short of 1584 pt either way, -31679 to 31679 twips | the level's `w:ind w:left="31679" w:firstLine="0"` |
| `font.size` | 0.9, 1, 1.5, 1637.5, 1638, 1638.05 | 0.5, 1638.4, 1638.45 | 1 to 1638 pt after rounding to a half-point: 2 to 3276 half-points | `w:sz w:val="2"` for 0.9 (1.8 rounds to 2), 3276 for 1638.05 (3276.1); in the run and the paragraph mark |

Two things beside the limits:
- **Word's `lineSpacing` writes an auto rule.** Every value it took was written `w:lineRule="auto"` with `w:line` 20 × the
  points, so 12 pt is single spacing, as Office JS documents it ("in the Word UI, this value is divided by 12"), and
  Word read each back as the points given. This package's setter had written `w:lineRule="exact"` (check 71 couldn't
  show the difference, Word having refused every line value there), and so a line spacing set here laid out as an exact
  height where Word's lays out a multiple. Fixed: the setter writes `auto`, as Word's does; the getter already read an
  auto line as `w:line` / 20 points. `toApiScript` expresses an auto rule, stated or the default, as `lineSpacing`, and
  refuses an exact or at-least one, where it had done the reverse.
- **A refused `setLevelIndents` leaves the list started.** `startNewList()` had put the paragraph in a new list before
  the indents were refused, so each refused case reads back Word's default level, 36 pt with a hanging 18 (the save's
  eight untouched `w:left="720" w:hanging="360"` levels). The shim does the same, the two calls being two steps there too.

**Implemented** (D2, the same day). `WORD_STORAGE` carries each row's `stored` range, the objects table's, and the five
setters' rows take Word's limits as their policy (`min`, `max`, `why`, as the width's "never negative" was): `before` and
`after` 0 to 31680 (the 65534 narrowing is folded into the reason: Word's storage runs to 65535, which its save writes
back as -1); the line row is `spacingLineAuto`, rule `auto`, 15 to 31680; a new row `lvlIndLeft`, the same `w:ind/@w:left`
entry as `indLeft`, -31679 to 31679, which `List.setLevelIndents` takes for its text indent (`Paragraph.leftIndent` keeps
the storage row: Word's own indent setter wraps there, D1); `sz` 2 to 3276. The label's indent (`setLevelIndents`' third
argument) keeps its storage rows, Word's setter not having been measured there. `withinWord` gives the policy's reason
where Word would keep the value as written (within `stored`) and what Word would read past that, so `spaceBefore` 1584.05
says "Word's own setter stops at 22 inches, 1584 pt (check 71b)" and -0.05 "Word 365 would read it as 65535".

**Tests** (`measurements.test.mjs`). Word's run pinned: the 25 refusals, each written value, the auto rule, the font's
rounding, the started lists, the save under its manifest holding what the run read and the two list levels Word wrote.
The shim's run of the same snippet held to Word's case for case: the same 25 refused, every value read back the same
(Word's single-precision 1583.94995117188 read as 1583.95), the same elements written, one difference listed: `spaceBefore`
0, which Word writes as nothing where the paragraph's style already gives 0 and this package writes as `w:before="0"`.
Check 71's difference list now has no D2 entry: the 20 cases Word refused below storage and this package wrote are
refused here too, so of its 96 cases the shim refuses 80 (60 past storage, 20 within it). `integer-attributes.test.mjs`
holds the 11 rows within `stored` and each narrowing to its reason. 1,630 tests pass.


## 66. A w14:paraId on every paragraph and row the API adds (2026-11-06)

Implemented at Jason's "commit, then Fix the table id gap". Word check 79 showed that, **in some files, one paragraph or row with no id makes Word 365 renumber the whole of `document.xml` at the next open**: a built table whose `w:tr` had no id kept 0 of 14, the same with an id on the row 14 of 14, and a plain file short of one paragraph's id 0 of 11. A file Word wrote kept all of its own through two more saves. That's one run of each file, `document.xml` only, and one table of one row.

**It isn't a rule for every file, and the mode isn't why.** Python's mode round (CR-038) varied the mode alone on the same Word save, and nothing moved: `79c-save-1.word.docx` loses all its ids for a body or row gap at modes 15 and 12, `76t18`'s Word save fills the gap at both, and `76t26`'s loses them for a footnote gap at both. So the file decides, and neither the mode nor a row against a paragraph does. What separates the files isn't known. DI-026 has the table and a lead, that `comments.xml`, its two side parts and a header are in the files that keep their ids. This section stands either way: with an id on everything, as Word's own saves hold in the body, it doesn't matter which kind of file a caller has.

**The gap.** A `w14:` address (`Body.paragraphAt`) lasts only while the ids do, and `Body.assignParaId` gave one only to a paragraph inserted straight in a body. Measured on Word's save, `Table.addRows` left 17 of 19 paragraphs and 1 of 2 rows with an id, and `Body.insertTable` 17 of 18 and 1 of 2. The sweep below found more: `TableRow.insertRows`, the two column verbs, `insertXml` holding a table, a table or paragraph in a new cell, and a control's text over several paragraphs.

**The change.** `paraIds.mts`'s `assignParaIds` gives every `w:p` and `w:tr` in what's added, at any depth, an id, where the story uses them. `Body.insertElement` calls it on each block it inserts, `Table.addRows`, `addColumns`, `TableRow.insertRows` and `TableCell.insertColumns` on what they add, and `endWithParagraph` and `ContentControl`'s four creators on theirs. `Body.assignParaId` now goes through it too.

- **The whole story decides, not the `Body`.** It climbs `PARENT` to the top, because a cell's own `Body` sees only that cell: a new cell in a document full of ids would have read as a document with none. A row's id counts as well as a paragraph's.
- **At creation, not on save.** A save reports and doesn't rewrite here (CR-017), and an id is wanted as soon as the content exists, for its `w14:` address.
- **A document using no ids stays so,** as before. A created package gets none.
- **`w14:paraId` only, no `w14:textId`,** as `assignParaId` has always done. Every file check 79 held had both, and check 80 shows Word doesn't need it.

**Not here.** A file that arrives with a gap isn't repaired, since a save doesn't rewrite. Word renumbers it as it would have.

**Other parts.** Python's third round (2026-11-06), on `79c-save-1.word.docx`: a new footer with no ids and no gap in the body renumbered the whole of `document.xml`, 0 of 18, and two paragraphs on one id only gave the later a new one. So a gap in any story counts, and the portfolio's inference is that a file with no comments renumbers everything for one missing id, while one with comments keeps them and fills the gap. That rests on one comment added and two files that held them. It reaches this package less than it could: the content API makes no header, footer or note, so none can arrive here with no ids, and a comment takes one (measured: `comments.xml` 1 of 1). What's added to an existing header goes through this section's code, but its story decides, so a header holding no ids stays without.

`test/para-ids.test.mjs` runs 23 routes on Word's own save, each leaving every paragraph and row with an id, none repeated, and Word's ids in place. 19 of its 27 tests fail on the code before this section. npm test passes 1,873 of 1,873, and typecheck passes.

**Check 80, run 2026-11-06, one run each, confirms it.** On this package's own output Word kept every id at open: 21 of 21 paragraphs and 3 of 3 rows with rows added, the same with a table, 18 and 1 with columns, 28 and 5 with all three, and those 28 and 5 through a save. The control, the same file with one new row's id taken off, kept 0 of 28 and 0 of 4. So the row's id is what decides it, on real output.

The save holds one paragraph more: `Body.insertTable` at `End` leaves a table last in the body, and Word adds the empty paragraph it wants there, with an id of its own. That's Word's, and the ids around it stand.

## 67. `shadingColor` on `TableRow`, and on `TableCell` and `Table` (proposed 2026-11-15)

The editor's request, made on Jason's word to it (2026-11-15: "ask core-ts for a TableRow.shadingColor setter").
- **Where it comes from.** The editor's Row shading (editor `cc362de`, ED-005 section 12.128) is a ribbon menu over its command `row.shading`.
- **Why it needs an engine form.** Without one the command has no Office JS line, so the editor's console and its agent can't shade a row as the ribbon does.
- **What the editor does once this is released:**
  - It adds the command's api line, `selection.paragraphs[0].parentTableCell.parentRow.shadingColor = "#FFFF00"`.
  - Its `api.test.mts` then holds the command and this setter to the same export, with tracking off and on.

**What Office JS has.**
- `TableRow.shadingColor`, `TableCell.shadingColor` and `Table.shadingColor`, each read and written, all WordApi 1.3.
- Its documentation says only that a colour is given as `#RRGGBB` or by its name.
- This package has no shading member on any of the three, and `test/office-js-subset.ts` lists none.

**What the editor writes now.** It asks the setter to agree with this, or to say where Word differs:
- **Form.** Each `w:tc` of the row gets its own `w:tcPr/w:shd`, as `w:val="clear" w:color="auto" w:fill="RRGGBB"`.
  - The rest of the `w:tcPr` is kept.
  - Any `w:themeFill`, `w:themeFillTint` and `w:themeFillShade` go with the colour they named.
- **Values.** `#RRGGBB` or six bare hex digits, written in upper case.
- **No colour.** Its No colour (`null`) takes the cell's own `w:shd` away, so a table style's shading shows again.
- **Merges.** A vertically merged cell is one cell.
  - Shading the restart cell writes the same `w:shd` on every continuation.
  - Shading a row that a merge reaches from above shades the whole merged cell.
- **Tracking.** The command is untracked. Word would record a `w:tcPrChange`, which the editor can only list as Word's.

**What isn't known.** Word has to answer all of these.
- **Q1, the form.**
  - What Word's `TableRow.shadingColor` writes: each cell's `w:tcPr/w:shd`, with which attributes; or the row's `w:tblPrEx`; or something else.
  - The same for `TableCell`, and for `Table`: the table's `w:tblPr/w:shd`, or each cell's.
- **Q2, the values.**
  - Which colour names Word takes, and what it writes for one.
  - What it does with a bare `FFFF00` and with lower case.
  - What it does with a value it doesn't know: `InvalidArgument`, or nothing.
- **Q3, clearing.**
  - What `""` writes: no element, `w:fill="auto"`, `w:val="nil"`, or white.
  - Whether `null` is refused.
  - The editor's `row-shading` round (`packages/editor-model/test/fixtures/row-shading/`, staged with the portfolio) answers what Word draws for each such form under a table style. It doesn't answer which form Word's own setter writes.
- **Q4, merges.**
  - Whether a row's setter touches only the row's own `w:tc` (for a continuation, the continuation) or the whole merged cell.
  - Which `w:tc` its getter reads.
- **Q5, tracking.**
  - Whether the setter under tracking records a `w:tcPrChange`, and for `Table` a `w:tblPrChange`.
  - Section 35 already lists and resolves both, so a tracked setter would only need to write one.
- **Q6, the getter.** What it reads:
  - **for a row whose cells differ:** `""`, the first cell's colour, or something else;
  - **for a row with no shading of its own, under a table style that shades it:** `""`, or the style's colour. The style's colour needs the style's `w:tcPr` resolved through its conditions, which `PropertyResolver` doesn't do today: CR-007 resolves only paragraphs and runs.
  - **for a theme fill:** the colour Word draws, as `Font.color` reads one since CR-008 phase 2, or the stored `w:fill`.

**The measurement.**
- **How:** an Office JS round through the portfolio's Word bridge, with the `check` verb, as `insertooxml-join`'s was.
- **The template:** unstyled, styled, banded and merged tables.
- **The checks:**
  - One check per question: each setter given `#FFFF00`, `FFFF00`, `#ffff00`, `yellow`, `Red`, an unknown name, `""` and `null`.
  - The getter read before and after each set, then the file saved.
  - The same again with tracking on.
- **What it gives:** Word's saves and the getters' JSON become the oracle under `test/`, as check 52's and the join round's are.

**The build after it.**
- **The members:** `shadingColor` on `TableRow`, `TableCell` and `Table`, in `Table.mts`, writing what Word writes and reading what Word reads.
- **The subset:** `test/office-js-subset.ts` and `Word.supported` gain the three.
- **The tests:**
  - Each setter's save held to Word's, through the Word shim too, with tracking off and on.
  - A mutant for each answer the round gives.
- **Where Word's answer departs from the editor's:** recorded here, for the editor.

**For Jason.**
- **D1:** whether to do `TableCell` and `Table` along with `TableRow`.
  - The editor asked only for the row. The other two are the same property a level down and a level up, and the round measures them for little more.
  - Recommended: all three.
  - **Decided 2026-11-17 (Jason): all three** ("yes, shading on cells and tables as well as rows").
- **D2:** whether to run the round before building, or build the editor's form now and correct it afterwards.
  - Recommended: the round first.
  - **2026-11-17 (Jason):** "ask the portfolio agent whether we can use word bridge for this". Asked the same day.
  - **The portfolio's answer, the same day** (from the bridge's `word-bridge/docs/phase-3.md` sections 8 and 10):
    - **Yes, with a limit.** The bridge is on and free, and a `check` round can run once Jason gives his word to run it. A check round carries code, so it needs his word and the VM's go.
    - **A `check` job doesn't save.** Word runs the page on a temporary copy and closes it unsaved. So the round gets no `.word.docx`, only `result.json` and what the script writes to `#out`.
      - So the XML comes from the script: `getOoxml()` of each table, row or cell range, as the join round read the body.
      - That is Word's Flat OPC serialisation of the range, not its saved `document.xml`. It may differ from a save in rsids and the like, and is recorded as such.
      - A check that saves would be a change to the bridge's code, and Jason's call.
      - **Later the same day, Jason's call** ("yes, send the spec"): the portfolio asked the VM session (to-vm 357) for a check job that saves.
        - A check job takes an optional `"formats": ["docx"]` (or `["docx", "pdf"]`).
        - After the script's answer, Word saves the copy. The bridge strips the pane's parts and token, records what it stripped, refuses the file if the token survives, and returns `<input>.word.docx` beside `check-result.json`.
        - The portfolio will say when it's installed, and its version.
        - The portfolio's advice, taken here: wait for it, since Word's saved XML is the point of the round.
    - **Tracking.** A script may set `document.changeTrackingMode` itself, once in each job, since each job is a fresh open. Revisions take the VM's Word user name as author.
    - **The rules for a script:**
      - It writes `#out` once and answers within the timeout.
      - It uses no `fetch`, XMLHttpRequest, `import`, WebSocket, `location`, navigation or storage.
      - Each check file is at most 1 MB.
      - The template is purpose-built and has no web-extension parts.
    - **Who builds it.** This package writes the template, a build script, `check.html` and the check scripts, as for the join round (`test/fragments/ij/`), and stages them under `bridge/staging/<set>/` with order and sha256 files. The portfolio then:
      - verifies the hashes;
      - scans the scripts for the forbidden calls and syntax-checks them in headless Chrome;
      - scans the template;
      - adds the meta and a control pair;
      - passes the set to the VM for its check and go.

### 67.1 The editor's `row-shading` round (2026-11-15)

**The round.**
- Word 365 16.0.20326.20318, bridge `22479f7`; every job silent, with no repairs.
- The files, Word's saves and its PDFs are in the editor's `packages/editor-model/test/fixtures/row-shading/` (its README's Run 1).
- Each file was opened and saved; no Office JS ran. So it answers what Word draws and keeps for each form, not what Word's setter writes.
- Read here from Word's saves and PDFs, not only from the editor's report.

**Under a table style that shades the cell** (the style's own `w:tcPr`, or `band1Horz` with banding on), in orange:

| The cell's own `w:shd` | Drawn | Word's save |
|---|---|---|
| none | the style's orange | none |
| `w:val="clear" w:color="auto" w:fill="auto"` | white: no colour, hiding the style's or the band's | kept |
| `w:val="nil"` | the style's orange | **dropped** |
| `w:fill="FFFFFF"`, `"FFFF00"` (with `clear`, `auto`) | white, yellow | kept |

So "no colour" can be written two ways, and they draw differently under a style:
- `w:val="nil"`, or no element, lets the style's colour show.
- `clear`/`auto`/`auto` hides it.

**A vertical merge.** Word draws the merged cell from its restart `w:tc` alone:
- restart yellow, continuation none: yellow down to the foot;
- restart none, continuation yellow: no yellow anywhere;
- both yellow, as the editor writes a merge: yellow.

**The editor's own save** (`shd3`) opens silently and draws as the editor draws it, and Word's save keeps every value.

**What this settles.**
- **Q3, half answered.** Which of the two forms Word's `shadingColor = ""` writes is still unknown, and it matters: one shows the style, the other hides it. The editor's No colour removes the element, the `nil` meaning.
- **Q4, narrowed.**
  - A setter that writes only a continuation's `w:tc` changes nothing Word draws.
  - Still unknown: whether Word's `TableRow.shadingColor`, on a row a merge reaches from above, writes the restart cell in the row above.
  - A getter reading that row's own `w:tc` would read what Word doesn't draw.
- **The Office JS round still decides the rest.** The setter's form (Q1), values (Q2), the `""` form, merges, tracking (Q5) and the getter (Q6).

### 67.2 The round staged: `core-ts-table-shading` (2026-11-17)

Jason, the same day: "yes", to "Shall I build and stage the round?".

**How it's built.** `test/table-shading/build.mjs` builds it; a rebuild is byte for byte.
- **The template:** `ts-template.docx`.
  - Its base is the editor's `shd1-style-forms-word365.docx`, Word 365's own save from the `row-shading` round (mode 15, the styles `ShadedTable` and `BandedTable`, both orange).
  - Only `document.xml` is replaced, by ten labelled tables. Every other part is as Word wrote it.

| Table | What it holds |
|---|---|
| T1 | plain, four rows, no shading |
| T2 | `ShadedTable`; rows 1 and 2 their own yellow |
| T3 | `BandedTable`, odd rows banded; row 1 its own yellow |
| T4 | plain; column 2 merged down rows 1 and 2 |
| T5 | the same, the restart yellow, the continuation none |
| T6 | row 1 yellow and blue; row 2 `w:themeFill="accent1"` over a stored `FF0000` (the theme's accent1 is `156082`); row 3 `fill auto` and none |
| T7, T10 | the table's own `w:tblPr/w:shd` yellow; row 2 cell 2 its own blue |
| T8 | plain, for the table setter |
| T9 | `ShadedTable`; row 1 cell 1 its own yellow |

**The jobs.** Nine `check` jobs, each a fresh open of the template, `formats: ["docx"]` so Word saves the copy after the script's answer.

| Job | What it measures | Question |
|---|---|---|
| `ts01-gets` | every getter, nothing set | Q6 |
| `ts02-row-hex` | `#FFFF00`, `FFFF00`, `#00b0f0`, `#123456`, and a theme-filled row | Q1, Q2 |
| `ts03-row-names` | `yellow`, `Red`, `lightgreen`, `nonsense` | Q2 |
| `ts04-row-clear` | `""` on styled, banded, plain and mixed rows, and `null` | Q3 |
| `ts05-row-merged-continuation` | the row a merge reaches from above, set; and cleared under a yellow restart | Q4 |
| `ts06-row-merged-restart` | the row the merge starts in | Q4 |
| `ts07-cell` | `TableCell`: hex, a name, `""`, a merge's continuation, a theme fill | Q1 to Q4 |
| `ts08-table` | `Table`: plain, styled, `""` and blue over the table's own shading, and over mixed cells | Q1, Q3 |
| `ts09-tracked` | the setters with change tracking on | Q5 |

**What each job reports.**
- Every getter, before and after, each in a sync of its own.
- Each set's error or read-back.
- Each table's XML as `getOoxml()` serialises the body.

**How it was checked.** Each script's plumbing ran through this package's Word shim, which has no `shadingColor` yet, so only the error paths ran.

**Where it is.** Staged as `bridge/staging/core-ts-table-shading/` with its order and SHA-256 files, for the portfolio to verify and pair with a control. It waits for the saving `check` job (to-vm 357).

### 67.3 Word's answers (2026-11-17)

**The runs.** Bridge `958f35f` (a `check` job that saves, installed that evening on Jason's word), Word 365 16.0.20326.20318. Five sets ran:
- `core-ts-table-shading`: ts01 to ts03 ran; ts04 stopped.
- `core-ts-table-shading-r`: ts04 again, as it was.
- `core-ts-table-shading-2a` and `-3`: the split.
- the controls, all silent.

What's kept: each job's `result.json`, each answered job's `check-result.json` and Word's save, `ts-template.word.docx`, in `test/table-shading/`.

**Every clear raises a false dialog: WD-004.** Word showed "There is not enough memory or disk space to update the display." and never answered:
- on all 13 clears: `""` on a row (styled, banded, plain, styled with none of its own, mixed, merged), on a cell (styled, banded) and on a table, and under tracking, and `null` on a row;
- on no job that set only colours.

The VM's resources were ruled out (VM 309), and Jason ruled it a Word defect: WD-004 in the portfolio's `docs/word_defects.md`, with this round's template and ts04c's script as its reproducer. So **Office JS has no working way to clear a shading in this build.**

**Q1, the form.** Every write is `w:shd w:val="clear" w:color="RRGGBB" w:fill="RRGGBB"`. The pattern colour is the fill's colour, not `auto` as the editor writes. Any `w:themeFill` (or tint or shade) in the cell is dropped.
- **TableRow:** each `w:tc` of the row (ts02, ts03).
- **TableCell:** that `w:tc` (ts07).
- **Table:** the table's `w:tblPr/w:shd`, **and** every cell's own `w:shd`, in the same form (ts08). It replaces whatever each cell held: T6's yellow, blue and theme fills, T9's own yellow, T10's own blue.

**Q2, the values.**
- `#FFFF00`, a bare `FFFF00` and lower case are all taken, and written and read back in upper case.
- Names are CSS's: `yellow` → `FFFF00`, `Red` → `FF0000`, `lightgreen` → `90EE90`.
- An unknown name throws `InvalidArgument`, `errorLocation` `TableRow.shadingColor` (ts03).

**Q3, clearing.** WD-004, above. Word gives nothing to follow.

**Q4, merges.**
- **On the row a merge reaches from above (ts05),** the row setter writes every `w:tc` in that row, the continuation's included, and not the restart in the row above. Word draws a merged cell from its restart (section 67.1), so on that row the merged cell's colour doesn't change.
- **On the row a merge starts in (ts06),** it writes that row's `w:tc`s, the restart included, and no continuation below. So the whole merged cell takes the colour.
- **`Table.getCell` at a continuation's place** (T4, [1,1]) throws `ItemNotFound` (ts07).
- **The row's cells:** a merge's continuation isn't one of them. Row 2 of T4 lists one cell (ts01).

**Q5, tracking (ts09).** Each `w:tc` written gets a `w:tcPrChange` holding its old `w:tcPr`; T6's old theme fill is kept there whole. Word also writes change records that record no change:
- **A grid change:** a `w:tblGridChange` holding the unchanged grid, in each table it touched (T1, T4, T6, T8).
- **A table-properties change** holding the unchanged `w:tblPr`:
  - for the table setter (T8), with the new `w:shd` beside it;
  - in T1, where a row and a cell were set.
- **An empty row change:** an empty `w:tblPrEx` with a `w:tblPrExChange`, on a row the row setter wrote (T4 row 2, T6 row 2), though not on T1's.
- **A neighbouring cell:** a `w:tcPrChange` holding the unchanged `w:tcPr` on the cell beside the one the cell setter wrote (T1 row 4 cell 1).

These are section 35's records, which this package already lists as one change and resolves.

**Q6, the getters (ts01, and each job's `after`).**
- **Format:** `#RRGGBB`, in upper case.
- **No shading:** `""` where nothing shades the cell.
- **Mixed:** `null` for a row or a table whose cells differ.
- **A table style's shading is read:** `ShadedTable`'s rows read `#FFC000`, and so do `BandedTable`'s banded rows. Its unbanded rows read `""`.
- **A theme fill is read as Word draws it:** `#156082`, accent1, where the stored fill says `FF0000`. Word's save then rewrites the stored fill to `156082`.
- **A table's own `w:tblPr/w:shd` isn't read by its cells:** T7's and T10's unshaded cells read `""`. Their table reads `null`, because one cell is blue.
- **After a set,** each getter reads the colour set.

**Not measured.** `null` on a cell or a table; what pressing OK on WD-004's dialog does; Word's own No Color button; another build of Word.

**For Jason, before the build.**
- **E1, clearing (`""` and `null`).** Word fails (WD-004), so there's nothing to follow. The options:
  - (a) Refuse with `InvalidArgument`.
  - (b) Take each cell's own `w:shd` away, so a table style's shading shows again, as the editor's No colour does. For a table, take the table's own as well.
  - (c) Write `w:fill="auto"`, which hides a style's shading (section 67.1).

  Recommended: (b), recorded as a departure while WD-004 stands, since it's what the editor writes and what "no colour" means where nothing else shades the cell.
- **E2, the form.** Follow Word: `w:color` equal to `w:fill`, theme attributes dropped, the table setter writing `w:tblPr/w:shd` and every cell. Recommended.
- **E3, merges.** Follow Word: a row setter writes its own row's `w:tc`s, a continuation's included, and never a restart in another row. `getCell` at a continuation's place throws `ItemNotFound`. Recommended, since the shim is held to Office JS.
  - This differs from the editor's command, which shades the whole merge. The editor has said it will follow Word.
- **E4, tracking.** Recommended: write a `w:tcPrChange` for each cell written, and for the table setter a `w:tblPrChange`, both of which record what changed. Leave out the records that record no change: the unchanged grid, the empty `w:tblPrEx`, the unchanged neighbour. That would be recorded as a departure.
  - The other choice is to copy Word's whole set.
  - Either way, Accept All and Reject All give Word's result.
- **E5, the getters.** Follow Word: read a table style's shading through its conditions, and a theme fill as drawn.
  - The first is new work. `PropertyResolver` resolves a table style's conditions for paragraphs and runs (CR-007), not for a cell's `w:tcPr`.
  - Recommended.

**Decided 2026-11-18 (Jason): E1 to E5 as recommended** ("decisions as recommended").
- **E1:** a clear takes the cells' own `w:shd` away (for a table, its own too). This is a departure while WD-004 stands.
- **E2, E3 and E5:** Word's form, merge rule and getters.
- **E4:** only the tracked records that record a change, a departure.

### 67.4 Implemented (2026-11-18)

**The members.** `shadingColor` on `Table`, `TableRow` and `TableCell`, read and written, in `Table.mts` over `tableShading.mts`. The Office JS subset and `Word.supported` gain the three.

**The setters** write what Word wrote in section 67.3.
- **Values.**
  - `#RRGGBB`, or six bare hex digits, in either case, written in upper case.
  - A CSS name in any case: the objects package's 140 that Word reads in a colour value, and CSS's seven `grey` spellings, as the objects package's `highlightNameForColor` takes them. Three names were measured; the rest of the table is CSS's.
  - Anything else is `InvalidArgument`, before anything changes.
- **The form.** Each cell written gets `w:shd w:val="clear" w:color` = `w:fill` = the colour, the theme attributes gone.
  - The row setter writes each `w:tc` of the row, in every branch of a kept `mc:AlternateContent`, a merge's continuation among them.
  - The table setter writes `w:tblPr/w:shd` and every cell of every row.
- **Clearing (E1).** `""` or `null` takes the cells' own `w:shd` away, and for the table its own too.
- **Tracked (E4).** `ChangeTracker.recordTcPrChange` and `recordTblPrChange` record the old properties once. `settleTcPrChange` and `settleTblPrChange` take the record away where the properties are back to what it recorded, as a run's are (check 24). A write that leaves a shading as it was records nothing.

**The getters** read what Word reads (E5).
- **A cell:** its own `w:shd` (`w:val="nil"` counting as none), else its table style's: the style's own `w:tcPr`, then each conditional format the cell is under, in the order they apply.
  - The conditions come from `TableContext.forCell`, CR-007's, so `w:tblLook` and the band sizes gate them as they gate a paragraph's.
  - A theme fill reads as drawn, through `resolveFill`.
  - The table's own `w:tblPr/w:shd` is never read.
- **A row or a table:** one colour where its cells agree, `''` for none, `null` where they differ, a merge's continuation left out.
  - **Inferred, not measured:** leaving the continuation out follows Word's count of the row's cells. In every case Word ran, a continuation agreed with its row.
  - **Typed as Office JS types it:** `string`, though the getter returns `null` where cells differ, as `Font` does (section 59.1).

**`Table.getCell`** throws `ItemNotFound` (a new class in `generalException.mts`, with Office JS's `code`) at the place of a merge's continuation, as Word does.

**A known difference: `cells` and `cellCount` still count a continuation's `w:tc`.** Office JS leaves it out, so its row reads one cell where this package's reads two (T4's and T5's second rows).
- Leaving it out here would shift the index of every later cell in that row, so the addresses `Body` gives cells (`body/4/1/1`) would change. The editor keeps those.
- The difference is pinned in the test (`asOfficeCounts`), and is left for a decision of its own if it's wanted.

**The tests.** `test/table-shading.test.mjs`, 26 tests:
- **The round's files:** under their manifest, with every clear's WD-004 dialog and every colour job's answer and save.
- **Each answered job's own script, run through the shim on the template**, its getters held to Word's before and after, cell by cell, its sets to Word's outcomes (`ItemNotFound`, `InvalidArgument`).
- **Each save held to Word's:**
  - Each table's and cell's shading changes exactly where Word's did, and to what Word wrote.
  - The comparison is against Word's own save of ts01, since Word's open and save normalise two shadings themselves, which a test pins: a `fill="auto"` with nothing to hide dropped, and a theme fill's stored value rewritten.
- **The tracked job:** a `w:tcPrChange` or `w:tblPrChange` exactly where Word's record changes something, holding Word's old shading; none of Word's records of no change; Accept All keeping the colours and Reject All giving the template back.
- **Each of the 13 clears (E1):** the target's own shading gone, the rest as it was, the getter then reading the style's colour, and the tracked clear's records.
- **Units:** the values and refusals, `getCell` at a continuation, a theme fill as drawn, the table's own shading not read, a continuation's own shading not making its row mixed, the record kept once and settled.

16 mutants were each caught, among them the editor's `w:color="auto"`, a continuation skipped, the cells or the table's own left by the table setter, the style, its conditions or the theme ignored, the table's own read, `getCell` returning a continuation, no record, theme attributes kept, a clear written as `fill="auto"`, names or bare hex refused, and no settle.

## 68. Text put between two items of one run (2026-12-22)

**Found by** docx4j-python, in its own writer, which is a port of this one. Jason asked it to put the finding to this
package, and it was reproduced here at `1c298b4` before the fix (Jason: "fix it", 2026-12-22).

**The defect.** A point between two items of one run that aren't `w:t` (two `w:tab`, two `w:sym`, a `w:sym` and a `w:tab`,
the two `w16se:symEx` a resolving load makes of a two-code emoji, CR-040) had no `w:t` to put text into, so a write there
made a run of its own. That run went beside the whole run holding the items, at its start or its end, not between them.
The `Range` returned kept the offsets asked for, so it read the wrong character. On `[`, then `<w:r><w:tab/><w:tab/><w:tab/></w:r>`,
then `]`, which reads `[\t\t\t]`:

| Write | At `1c298b4` | Now |
|---|---|---|
| `Range(2, 2).insertText('x', 'Before')`, or `'Start'` | `[x\t\t\t]`, the range returned reading `\t` | `[\tx\t\t]`, reading `x` |
| `Range(1, 2).insertText('x', 'After')` | `[\t\t\tx]` | `[\tx\t\t]` |
| `Range(2, 3).insertText('x', 'Replace')` | `[\t\tx]` | `[\tx\t]` |
| the same under tracking | `Before`: `[x\t\t\t]`; `Replace`: `[x\t\t]` | as untracked |
| `insertOoxml` of one paragraph, `insertContentControl`, `insertItemsAt` at 2 | `[x\t\t\t]` | `[\tx\t\t]` |
| `insertComment` at 2 | its markers and reference before the run | between the first tab and the others |
| on a resolving load of CR-040's `[1212]`, `Range(3, 3).insertText('x', 'Before')` | `[x1212]` | `[12x12]` |
| on `[`, `<w:r><w:t>a</w:t><w:tab/></w:r>`, `]`, `insertOoxml` of one paragraph at 2 | `[xa\t]`; tracked, `[a\tx]` | `[ax\t]` |
| the same with `insertComment` or `insertContentControl` | the markers or the control before the run; tracked, the control after it | between the `w:t` and the tab |
| a `w:br`, `w:cr`, `w:noBreakHyphen` and `w:softHyphen` in one run, `x` put at each boundary | `[xxx\v\r\u001e\u001f]` | `[\vx\rx\u001ex\u001f]` |

docx4j-python had it only untracked, with the text at the run's end. Here every route that puts something at a point had it,
since each placed its run beside the neighbouring segment's run. Which side depended on `prefer`: a write going in
`'after'` (`Before`, `Start`) went to the run's start, and one going in `'before'` (`After`, `Replace`) to its end.

**The cause.** `Paragraph.splitAt`, which every writer calls before placing anything at a point, split a run only inside a
`w:t`. A point between two segments of one run was left unsplit. The untracked text write's own branch for "no `w:t` to
extend" didn't split either.

**Fixed:** `splitAt` splits the run between its items where the segments either side of the offset are in one run
(`splitRunBetweenItems`). The second run takes a copy of the run properties, as a split inside a `w:t` does. Items in one
branch of a run-level `mc:AlternateContent` split that branch as `splitRunAtItem` already does for text (CR-012 section 12.2).
Items either side of such an element split the run at the element. `spliceText`'s untracked branch makes the same split
before it places its run. So every writer at a point lands there, tracked or not: `insertText` at every location,
`Replace`, `insertOoxml` inline, `insertContentControl`, `insertComment`'s markers, `insertItemsAt` and the tracked
insertion. A font write over one of the items took it alone already, through `isolate`, and still does. Neither form is
measured in Word: no check puts text between two tabs of one run. Word's own runs either side of what it types are its
business; the text's place is not.

**The tests.** `test/content.test.mjs` has one test: every location on three tabs in one run, untracked and tracked, the
text and the range returned; `Replace`; two `w:sym`, and a `w:sym` and a `w:tab`; `insertOoxml`, `insertContentControl`,
`insertItemsAt` and `insertComment`'s markers; `insertOoxml`, `insertComment` and `insertContentControl` at a point between
a `w:t` and a tab of one run; `x` put between a `w:br`, a `w:cr`, a `w:noBreakHyphen` and a `w:softHyphen`; the run properties on both pieces; and a font write on the middle tab. `test/emoji.test.mjs` has the
resolved two-code emoji, untracked and tracked. The insertions fail at `1c298b4`.

docx4j-python fixed the same defect the same way at its `a684100` (its CR-013 section 14.14, `ff7adea`). Its cause was
this package's: its split cut only inside a `w:t`, and its writers placed beside the neighbouring segment's whole run.

Full suite 2,370 of 2,370 on Node 24 at 4 workers (the portfolio's slot), typecheck clean.

## 69. Sections, `getHeader` and `getFooter` (2026-12-29)

Jason, 2026-12-29, on CR-023's D3 (an adapter that would have wired a header by hand): "let's make a real getHeader/getFooter".
The Word round that settles section 69.3 (`test/headers-footers/build.mjs`) ran the same day on his word ("yes, do all three"):
its answers are in section 69.5, and what was built to them in section 69.6.

### 69.1 What there is

`HeaderPart` and `FooterPart` give a `Body` over a header or footer the document has. There is no way to say "the second section's
first-page header", none to make a header a document lacks, and no section at all: `document.sections` throws `NotSupportedError`
in the Word shim.

### 69.2 The API

Office JS's, from Microsoft's typings (`@types/office-js` 1.0.618):

| Member | API set |
|---|---|
| `document.sections`, a `SectionCollection`: `items`, `getFirst()`, `getFirstOrNullObject()` | WordApi 1.1, 1.3 |
| `Section.body`, "doesn't include the header, footer, and other section metadata" | 1.1 |
| `Section.getHeader(type)`, `Section.getFooter(type)`: a `Body`; `type` is `Primary`, `FirstPage` or `EvenPages` | 1.1 |
| `Section.getNext()`, `Section.getNextOrNullObject()` | 1.3 |

Here:

```ts
const [first] = await pkg.getSections();      // reads the header and footer parts once
first.getHeader('Primary').insertParagraph('Confidential', 'End');
first.getFooter('Primary').insertText('Page footer', 'Start');
```

- `await pkg.getSections()`, then `pkg.sections`, as `getBody()` and `body` are. `getHeader` returns its `Body` at once, so a line
  of Office JS chains here as it does in Word. `Word.run` reads the sections before the callback.
- A header part opened that way and not changed is copied from its source on save, by CR-025 section 2.2's comparison
  (`isUnchangedSinceRead`), so reading the sections doesn't rewrite every header.
- `insertBreak` with a section break, `pageSetup`, `borders` and `Range.sections` aren't part of this.

### 69.3 What only Word can answer

The typings don't say, and each changes what is written:

| | Question | Jobs |
|---|---|---|
| Q1 | A header the document lacks: what does it read as, and does reading it make one in the save? | h00, h01, h02 |
| Q2 | Written, what is made: the part, its reference, its first paragraph (is there an empty one before what was added?), its style (`Header`?) | h03 |
| Q3 | A `FirstPage` or `EvenPages` header written with `w:titlePg` or `w:evenAndOddHeaders` off: is the switch turned on, or is the header stored and never shown? | h04, h05, h12 |
| Q4 | A section that inherits: does it read the earlier section's text, and does a write change that header, for both sections, or give the section one of its own? | h06, h07, h08, h09 |
| Q5 | A header stored with its switch off: is it given? | h10, h11 |
| Q6 | `clear()` and `Replace` in a header; its `type` and `style` | h13, h10 |
| Q7 | Tracked: is a made header's text an insertion, and what of an inherited one? | h14, h15 |
| Q8 | A type spelled another way, or none | h16 |
| Q9 | `Section.body.text` at a section break, `getNext()` on the last section | every job's `sections` |

The round is `core-ts-headers`: 22 `check` jobs over five templates, each made for this from Word's own save that
`core-ts-table-shading` used, no corpus document. A job writes, reads back and lets Word save the copy; five have a twin (`-w`) that
reads nothing after the write, and h00 asks nothing of the sections, so a header that reading alone makes shows. The build gives
the same bytes in any time zone, and every script has run on a stand-in for Office JS, so Word is the first thing that can
surprise it.

### 69.4 Decisions

| | Question | Recommendation |
|---|---|---|
| D1 | The shape: `await pkg.getSections()` once, then `getHeader` returning a `Body` at once; or `await section.getHeader(type)` with no reading ahead | The first. Office JS code runs unchanged, and `test/office-js-subset.ts` can hold it |
| D2 | A header the document lacks | Made when asked for. If Word's save has none after a read (Q1), one made here and left empty is taken out again on save |
| D3 | A write to an inherited header (Q4) | What Word does. If it changes the earlier section's, a way to give the section its own (python-docx's `is_linked_to_previous`) is an extension to consider then |
| D4 | The switches (Q3) | What Word does. If it leaves them off, a caller has to be able to turn them on, so `differentFirstPageHeaderFooter` and `oddAndEvenPagesHeaderFooter`, Office JS's `pageSetup` names, come with this |
| D5 | CR-023's adapter | Uses this for its header and footer scenarios, so nothing there is glue |

### 69.5 What Word answered

The round core-ts-headers, Word 16.0.20326.20440, 2026-12-29: 22 jobs, each silent, no step failing. Results and Word's saves are in
`test/headers-footers/results/`, with a SHA-1 manifest.

| | Answer |
|---|---|
| Q1 | It reads as one empty paragraph in Word's `Header` (or `Footer`) style, and **asking makes it**: asking for any one makes all six of the first section's, and Word saves them, with the four styles. A document whose sections alone are read is left as it was |
| Q2 | `insertParagraph(text, 'End')` puts the new paragraph **before** the empty one, in its style, and the empty one stays last. `insertText(text, 'Start')` goes into the empty one. In a header that has text, the new paragraph goes last, as anywhere |
| Q3 | Neither switch is turned on. The header is written, and not shown |
| Q4 | An inheriting section gives the earlier section's header, and **a write to it changes that one**, for every section showing it. Where no section has one, it is made in the first, whichever section was asked |
| Q5 | Yes: a stored first-page or even-page header is given, and written, with its switch off |
| Q6 | `clear()` leaves one empty paragraph. `type` is `Header` or `Footer`; `style` is the paragraphs' |
| Q7 | A made header's text is an insertion, the header itself and its last paragraph's mark not. An inherited one is written as it is untracked |
| Q8 | Any case (`primary`, `PRIMARY`); `''` and `null` are `Primary`; `First` and `Default` are `InvalidArgument` |
| Q9 | `Section.body.text` leaves the section break out. `document.body.text` has U+000C there. `getNext()` after the last is `ItemNotFound`. `Section.body.type` is `MainDoc` in a document of one section, `Section` in one of several |

### 69.6 What was built

`src/model/content/Section.mts` (the views), `src/packages/sections.mts` (the parts), `document.sections` in the Word shim. D1, D3, D4 and
D5 as recommended:

- **D1.** `await pkg.getSections()`, then `pkg.sections`, `Section.getHeader(type)` and `getFooter(type)` at once. `Word.run` reads them
  before the callback. A header part read this way and not changed is copied from its source on save (`XmlPart.openedToRead`). One
  that can't be read throws when it is asked for, so the others, and `Word.run`, still work. So does a script on a document whose
  sections can't be read at all (a styles part that won't parse): only `document.sections` throws, and says why. Over the 537 test
  documents that load, a `Word.run` that asks for no section saves the same parts as before this change.
- **D3.** A write to an inherited header changes the earlier section's, as Word's does. Giving a section one of its own isn't in
  Office JS; section 71 adds it here.
- **D4.** `Section.pageSetup.differentFirstPageHeaderFooter` (`w:titlePg`) and `oddAndEvenPagesHeaderFooter` (`w:evenAndOddHeaders`, for the
  whole document), read and set. Setting either isn't a tracked change. Word's own setters weren't measured.
- **`Section.body`** is the document's `Body` where there is one section. Where there are several it is a view to read (`text`, `type`,
  `style`, `paragraphs`); its paragraphs can be written. `Body` gains `type` and `style`, to read.
- **A header or footer keeps its last paragraph**, emptied, as a cell does (`tableRules.mts`): `clear()` had left a part holding none.
  Word measured `clear()` untracked (h13); deleting the only paragraph, and either under tracking, follow the cell's rule.

**D2 departs from Word, and from its recommendation, which was to follow Word's save.** Only the header asked for is made, not all six,
and one made and never written to isn't saved. Otherwise a program that lists a document's headers would add empty parts and styles
to it. It shows nothing different in Word. A `Body` of one is still good after the save, and written then, it is in the next.

**The rule of Q2** is applied to any header or footer holding one empty paragraph, Word's own from an earlier save too. The round measured
it only on one Word had just made; by the time the text goes in, the two are alike.

**The tests** (`test/sections.test.mjs`): build.mjs's files held to the SHA-256s of what Word was given; each job's own script run through
the shim, every fact it reports held to Word's, and its save's headers, references and switches held to Word's save. Fourteen mutants
of the code each fail a test. Known differences:

- An error's name and message are this package's; its `code` is Word's.
- `document.body.text` ends a section with `\r` here, where Word gives U+000C. It is older than this section and not changed by it.
- Tracked, a paragraph inserted at the End of a header with text: Word marks the paragraph before it as inserted, this package the
  new one. That is how every `Body` here has written it.

## 70. A built-in list style brings its list (2026-12-29)

**Found by** docx4j-python, reading this package, and passed on from Jason: "tell core-ts that a List Bullet or List Number it
adds has no bullet or number at all, which is an issue". Approved here the same day, to docx4j's rule (its CR-103, `d517fc0d3`).

**The defect.** Section 41 dropped `w:numPr` from every style it took from docx4j's `KnownStyles.xml`, since no list came with
the file. Right for the nine headings, whose `w:numId` 3 is a list of the document the file was taken from. Wrong for two others:

| Style | Before | Now |
|---|---|---|
| `ListBullet` to `ListBullet5`, `ListNumber` to `ListNumber5` | An indented paragraph style with no bullet or number | Word's bullet or number, at Word's indent |
| The list styles `111111`, `1ai`, `ArticleSection` | A list style with no list | Word's nine levels, linked to the style |
| `TOCHeading` | Its `w:numId` 0, "not numbered", gone, so it took a number where the document's own `Heading1` is numbered ("3. Contents") | Kept |

**The rule.** `src/parts/wml/knownNumbering.mts` carries docx4j's `KnownNumbering.xml` verbatim: Word 365's 13 definitions. A list
style that `styles.ensure` adds brings a copy of its own.

- **Always at new ids**, both `w:abstractNumId` and `w:numId`, even where the document already has the number the file names.
  Otherwise the style would join the document's own list.
- **A definition is found by the style it names** (`w:pStyle`, or `w:styleLink`), not by `w:numId`. `KnownStyles.xml` here is docx4j's
  older file, whose headings name 3, which in `KnownNumbering.xml` is Article / Section: by number they would read "Article I."
- **The `w:nsid` is Word's**, as docx4j keeps it, unless the document has a definition with it already; then it is a new one.
  A file can hold Word's definition for `ListBullet` and no `ListBullet` style. That definition is left alone and not joined.
- **A document with no numbering part gets one** holding these definitions and no others.
- **Once a document.** A style already there is left as it is, list or no list, as `ensure` leaves any style.
- A numbering part that can't be read makes `ensure` throw for a list style, with nothing changed. Any other style never reads it.

`ensure` for a list style now changes the numbering part as well as the styles part. `StylePackageLike` gains `refresh()`, which
`WordprocessingMLPackage` has.

**Not done:** the rest of docx4j's CR-103, which moved `KnownStyles.xml` and the default styles to Word 365's own forms. It changes
how every new document looks, so it is Jason's to decide apart from this.

**The tests** (`test/known-styles.test.mjs`): the file held to docx4j's by its SHA-256; the 13 styles, saved and reloaded, each with
Word's definition and its labels; a document whose own lists take `w:numId` 1 to 13, which docx4j's test has as 1 to 5; the leftover
definition; TOC Heading under a numbered Heading 1, and Subtitle, whose level names no list; a document's copy its own; the
unreadable part. Ten mutants of the rule each fail one. Two list styles added to each of the 312 fixtures that load: no style joined a
list, and no text moved in the 297 that then save (the other 15 are check 72's misplaced content, refused on save as before).

**Word.** docx4j's round `cr103-ls` opened these 13 definitions, added by the same rule, with no repair and with Word's labels. This
package's own output hasn't been opened in Word.

## 71. A header linked to the section before, or its own (2026-12-29)

**Asked by** Jason, of section 69's `getHeader`: "how would a caller know whether that section is linked to previous or has its own
header?" It couldn't. Then, to a plan with these methods as its second step: "proceed in the order suggested".

**Office JS has no answer.** `Section.getHeader` gives an inheriting section the earlier section's header, a write changes that one, and
neither the API nor its documentation says so. A request of December 2021 for a way to read and set Link to Previous was still open,
with no reply from Microsoft, on 29 December 2026
([Tech Community](https://techcommunity.microsoft.com/idea/microsoft365developerplatform/office-js-add-in-add-functionality-to-set-linktoprevious-to-word-headerfooter-se/3033549)).
VBA has `HeaderFooter.LinkToPrevious`, python-docx `is_linked_to_previous`, Aspose.Words `IsLinkedToPrevious`.

**The methods**, on `Section`, extensions to Office JS. `getHeader` and `getFooter` are unchanged, so Office JS code does here what it does
in Word:

```ts
two.isHeaderLinked('Primary')    // true: it shows an earlier section's
two.unlinkHeader('Primary')      // from now on it has its own
two.isFooterLinked(type); two.unlinkFooter(type)
```

They are synchronous, after `await pkg.getSections()`, as `getHeader` is. With an `await` to forget, the next write would go to the shared header.

### 71.1 What Word does

The round core-ts-header-link, Word 16.0.20326.20440, 2026-12-29: a trusted script, `header-link`, setting `LinkToPrevious` in 17 cases, each
run with every section's state read before and after, and again with nothing read (`test/headers-footers/link/README.md` the spec,
`results-link/` the results, with a SHA-1 manifest). No step raised.

| | Answer |
|---|---|
| Unlinked | The section gets **a copy** of the header it was showing, its text, formatting, table and field with it, and that one reference alone, not all six (l02, l04, l07, l08) |
| The next sections | One that inherits shows the copy, and what is then written to it (l03) |
| Where no section has any | An empty paragraph in the `Header` or `Footer` style, a part of the section's own (l05, l06) |
| Its own already, or the first section | Nothing changes. The first section's is never linked, even told to be (l12, l14) |
| `LinkToPrevious` where no section has any | True after the first section (l01, l06) |
| What the copy shares | A picture's file. The content control, the drawing, the tracked insertion and every paragraph get ids of their own. **A bookmark stays with the original**, since its name is the document's one (l09) |
| Track Changes | Unlinking and linking record nothing (l15, l16) |
| Linked again | The section's own header is discarded and the earlier one's shown (l10, l13) |
| Reading alone | Makes the first section's six, as section 69.5's Q1 has it (l01 against l00); the readings changed nothing else in any case |

### 71.2 What was built

`PackageSections.isLinked`, `unlink` and `copy` (`src/packages/sections.mts`), to the table above. Beyond it:

- **An empty one made by unlinking is saved**, where one made by `getHeader` and never written to isn't (section 69's D2). The section is
  then to show nothing, whatever the first section is given later.
- **A `Body` taken before the unlinking is still the shared header.** Take it after.
- **A reference that names no part** counts as none, as `getHeader` takes it, and the copy's takes its place.
- **Content the read of the header dropped** (CR-025) is missing from the copy too. The copy carries the same warnings, so a save is
  refused where the same change to the original would be, unless `checkLossOnSave` is off.
- **Every part the header names is shared with the copy**, as Word shares a picture's. Word was measured with a picture only. A
  chart in a header would be shared too.

**Not offered:** linking a section again, which discards its header. It was measured (l10, l13, l16) and nobody has asked for it.

**The tests** (`test/sections.test.mjs`): the inputs held to what Word was given; each case's steps taken here, with whether each
section is linked, and its text, held to Word's at every step; each save's headers and references held to Word's, for the cases that
unlink; the copy's ids and picture held to the same facts of Word's; and the rules above. Twelve mutants of the code each fail a test.
This package's own output hasn't been opened in Word.

The full suite passes 2,461 of 2,461 (Node 24).

## 72. A document's own built-in styles, whatever their ids (2026-12-29)

**Found** while section 70 was being checked, on a file of German Word's. Jason, to "Shall I fix `styles.ensure` to use a document's own
styles whatever their ids, add the option to choose list ids, and push both to origin `main` when the tests pass?": "yes".

### 72.1 The defect

`styles.ensure` looked for a style by its id. Word writes the built-in styles under ids in its own language, with the name it stores
(`w:name`) the same in all of them: in German, Normal is `Standard`, heading 2 `berschrift2`, Default Paragraph Font
`Absatz-Standardschriftart`. So in such a document:

| Call, on docx4j's b0-german.docx | Added with it, beside the document's own |
|---|---|
| `ensure('ListBullet')` | A second default Normal |
| `ensure('Hyperlink')` | A second Default Paragraph Font |
| `ensure('Quote')` | Both |
| `ensure('TableGrid')`, and so `insertTable` | A second Normal Table |
| `ensure('Heading2')` | A second heading 2, with Normal and Default Paragraph Font |

Word reads two styles of one built-in name as one, and the later definition is the one it uses (docx4j's round styleids-w1). The added
ones come last. So the whole document took docx4j's Normal: in that round's d1, body text in Courier New became Arial, and the
document's own heading 2 was replaced. 0.2.0 to 0.9.0 have this. docx4j and docx4j-python had it too.

A comment had a smaller form of it: its two styles are added by another route, and named `Normal` and `DefaultParagraphFont`, ids such a
document doesn't have.

### 72.2 The rule

Which of a document's styles is Word's heading 2 is one rule, agreed by docx4j (`c983ea346`), docx4j-python and this package (docx4j-python's CR-051
section 3.1 has Word's answers, from docx4j's rounds styleids-w1, normal-default and style-fallbacks). It is `ownVersionOf`, in
`src/model/content/builtInStyles.mts`:

- **The same `w:type` and the same `w:name`, in any case.** Never the id alone.
- **Not a `w:customStyle`**, unless the built-in's own definition is custom, as the linked character styles' are.
- **A name is taken up to its first comma** where no style has it outright. This is a choice, not Word's reading: Word makes
  "heading 2,h2" a custom style with an alias.
- **The built-in's id counts with it** on a style that has no name, or on a custom one of the same name.
- **For Normal, Default Paragraph Font, Normal Table and No List**, the document's default style of that type, whatever it is called.
- **A linked character style** is the one the document's paragraph style links to. German Word calls heading 2's "Überschrift 2 Zchn".
- **Of two that fit, the later**, since that is the definition Word uses.

docx4j's code differs in one small way: a style with the built-in's own id, type and name is taken before any other of the name, where here
the later one is, or one that isn't custom. (At `c983ea346` it also took the first of two that fit, and a style with the built-in's id and
name whatever its `w:type`. `a7cf54ad5` changed both to the rule above.)

What `ensure` does with it:

- **An added style names the document's own** in `w:basedOn`, `w:link` and `w:next`. What the document lacks is added, as before.
- **Where the document has the style asked for under another id, a copy of the document's own definition is added under the id asked
  for.** `ensure` promises that the id can be used afterwards, and the synchronous writers rely on it (`insertTable`, `hyperlink`, a
  placeholder, a header). Word reads the copy and the original as one style, and they say the same, so nothing changes: docx4j's round
  styleids-w2, f3.
- **Where a style of another name has an id that an added style needs**, the added one takes the id with 1, 2, ... after it, as Word's
  save does (`TableNormal1`), stepping past any id another built-in goes by. An id that was asked for and belongs to another style is
  left alone, as it always was.
- **An added style is never based on itself.** pandoc's default table style, "Table", is based on `TableNormal`, which its styles part
  doesn't define; a copy of it under that id would have been.

A comment's two styles follow the same rule, but bring no base style the document lacks, as before.

### 72.3 `styles.idFor`

A new method: the id the document has a built-in under, or undefined. It adds nothing and leaves the styles part untouched.

```ts
const id = (await pkg.styles.idFor('Heading2')) ?? 'Heading2';   // 'berschrift2' in a German document
await pkg.styles.ensure(id);                                     // adds it only where there is no heading 2
```

It is docx4j's `activateStyleForId` without the adding, and differs in one case: where the id `Heading2` belongs to "My Heading" and heading 2
is `Heading21`, docx4j answers `Heading2` and this `Heading21`.

### 72.4 The ids of an added list

The editor's request, for a document several people edit at once and merge by `w:numId` and `w:abstractNumId`, where each has to choose
ids of its own, as `numbering.newList` and `numbering.restart` allow:

```ts
await pkg.styles.ensure(['ListBullet', 'ListNumber'], { lists: { ListBullet: { numId: 48213377, abstractNumId: 51200945 } } });
```

They are given by list style, since one call can add several lists. Either id may be left out, and the next free one that nobody chose is
taken. An id in use, one chosen twice, one out of range and an entry for a style that brings no list each throw, with nothing changed: no
numbering part is made, and an existing one isn't unmarshalled. An entry for a list style the call doesn't add isn't used, which
includes one copied from the document's own, since the copy keeps the document's list.

### 72.5 A list level linked to the original

A German document's List Bullet is `Aufzhlungszeichen`, and its list level names that id (`w:pStyle`). A paragraph in the copy, `ListBullet`,
then showed no bullet here: the `Emulator` gives a level that names one style to that style alone. Two paragraph styles of one name, neither
custom, now count as one there, since Word reads them as one. No parity golden moved.

docx4j lost the bullet too, and has the same rule since `a7cf54ad5` (`PropertyResolver.isSameStyle`). **Word 365 agrees**: its round styleids-w3
has a paragraph in `Aufzhlungszeichen`, one in the copied `ListBullet` and another in the first, and Word bullets all three alike.

**`6f34f74` fixed half of it.** The text model asked the same question in a second place, a walk of its own in the `Extractor`, which wasn't
changed. So the copy's paragraph had its label, but no `numbering` on its block, and Markdown, which goes by that, wrote it as a plain
paragraph and not a list item. Found on 2026-12-29 when docx4j's commit, which changes its own `Extractor` too, was read against this package.
The `Extractor` now asks the `Emulator`, so there is one rule. The test for the copied style had looked at labels only.

### 72.6 What wasn't changed

- `paragraph.styleBuiltIn` goes by id, so it reads `Other` on a German document's `berschrift2`. `paragraph.style` goes by name, and reads
  `heading 2` where Office JS gives `Heading 2`.
- `insertOoxml` and Word fragments reconcile styles by id, as Word's own `insertOoxml` does (CR-005 section 11.6).
- The glossary's own styles part takes its Placeholder Text style as before (section 63).

### 72.7 The tests

`test/style-ids.test.mjs`, over `test/style-ids/` (with a SHA-1 manifest): docx4j's five documents and its `ActivateStyleOtherIdsTest`
(`c983ea346`), and a file of German Word's from its test resources.

- **Every built-in.** Each of the 164, and all of them in one call, on b0-german and the German Word file: the document's own styles as they
  were, no second default style but a copy of the document's own, and nothing an added style is based on or linked to missing.
- **Against docx4j and Word.** What is added has the ids and references of docx4j's output in the round styleids-w2, and the document's
  paragraphs read here as they do in Word's saves of that output.
- **What else adds styles:** `insertTable`, `hyperlink`, a placeholder and a header, saved and reloaded; and a comment.
- **The list ids**, the refusals changing nothing, and the copied list style: its labels, and since the correction in section 72.5 its blocks'
  numbering, held to Word's save in the round styleids-w3 (two files added to `word/`), and its Markdown.
- Thirty mutants of the code each fail a test.

**An English document gets what it got.** Eleven styles in two calls over 131 of the repository's documents, compared with the build before:
the same styles added, and the same styles and numbering parts saved, but for one. That is pandoc's, whose Table Grid is now
based on its own default table style, with no second default added.

**This package's own output has been opened in Word** since, section 72.8.

The full suite passes 2,480 of 2,480 (Node 24), the correction in section 72.5 included.

### 72.8 This package's own output in Word 365

Jason, 2026-12-29: "run the Word check then start CR-039". Until then only docx4j's output by this rule had been through Word. The
bridge round `core-ts-own-styles` (Word 16.0.20326.20440) opened, saved and drew five files, which `test/style-ids/build-own.mjs` writes:

| | file | what |
|---|---|---|
| o1, o4 | `b0-german.docx`, `german-word2019.docx` | unedited, to compare with |
| o2, o5 | the same two | with everything here that adds a style: `ensure` of Heading2, Heading3, Quote, ListBullet and ListNumber, a paragraph in each, a hyperlink, a table, a comment, a placeholder and a header |
| o3 | `b0-german.docx` | given a List Bullet of its own, `Aufzhlungszeichen`, and then a copy of it, with a paragraph in each and another in the first |

**Word opened all five silently,** with no repair and no dialog, and so did both controls.

- **The text that was there is as it was.** In Word's saves of o2, o3 and o5 it has the style, the list label, the font and the spacing it has in
  Word's saves of the unedited files. In o3's PDF it is drawn in the same places too. The pages of o2 and o5 are drawn smaller, to
  make room for the comment, so there only the faces and colours compare.
- **What was added reads as it does here.** Every paragraph of the three edited files reads alike in this package's file and in Word's save of it, but
  that Word leaves out a table cell's line spacing where it is single. Heading2, asked for by its English id, is drawn as the
  document's own `berschrift2`.
- **The lists are drawn:** bullets in all three files, o3's three alike, and 1 and 2. In o2 the numbers are close to their text, since "1." in 14 pt
  Courier New is 16.8 pt wide in an 18 pt indent.
- **Word made one style of each pair.** Its saves give no style name twice, and have one default of each type.

`test/style-ids/own/` has the files, Word's saves and its PDFs, in the same SHA-1 manifest, and `style-ids.test.mjs` holds the readings to them.

## 73. A bound control round a cell, a row or a table (2026-12-30)

**Found** by asking whether docx4j's CR-106 (`0e2af61d4`) and docx4j-python's CR-049 apply here. A check of this package that changed no code
answered that it could write files Word can't open, and could damage the data. Jason, to "Shall I make the fixes for linked rows, cells and
tables in docx4j-core-ts now, including this one, and show you the result before committing?": "yes".

### 73.1 The defect

Word 365 reads a control bound by `w:dataBinding` as plain text, whatever its type (section 61). A plain-text control can't hold a table row,
or more than one cell, or, bound, more than one paragraph. Word says it found unreadable content in such a file, and its repair drops the rest
(docx4j-python's rounds cr049-w0, cr049-w1 and cr049-w2). Section 61 held block controls to one paragraph. A control round a cell or a row
wasn't looked at, and in 0.9.0:

| Call | What it did |
|---|---|
| `applyBindings`, a control round a row or several cells | Wrote the value into the first cell, in a file Word repairs either way |
| `applyBindings`, a cell of two paragraphs | Wrote the first and kept the second, which Word repairs |
| `updateFromContentControls` after it | Wrote all the control's text to the node, a row's every cell and a cell's every paragraph. Each fill and write-back made the value longer |
| `cell.value`, `row.values`, `table.values`, `paragraph.text =`, `paragraph.delete`, `body.clear`, `insertOoxml` in a bound cell | Changed the text and not the node, so Word put the old value back on open |
| `insertParagraph`, `insertTable` or `insertXml` in a bound cell, a column added at its edge, `setMapping` on a row | Made a file Word repairs |
| An XHTML control (`od:ContentType`) round a cell or a row | Put paragraphs straight into the row or the table |

### 73.2 What Word does

Measured by docx4j-python, whose rounds are copied to `test/bound-cells/` with what Word did with each file (`word.tsv`):

- **Opened silently:** a bound control round one cell of one paragraph, and round a table of one cell. So is `w:richText`, unbound, round a
  row or a table.
- **Repaired, with text lost:** round a row, even of one cell; round several cells; round a cell of two paragraphs or with a table in it; round
  a table of more than one cell; round a table, of one cell too, and a paragraph (its round cr049-d); round other controls (cr014-nc). An unbound control with `w:text` round a row, several cells or a table is repaired as well.

**The kinds those rounds didn't have.** Jason, 2026-12-30, on a list, a combo box or rich text round two paragraphs: "have we tested what Word does in this
case?" It hadn't been. The rule for them was docx4j's alone. The bridge round `core-ts-bound-kinds` (Word 16.0.20326.20440, 21 files,
each twice and alike) has a drop-down list, a combo box, a date, a check box, and `w15:dataBinding` to a node holding plain text:

| Round | A list, combo box, date or check box | `w15:dataBinding` to plain text |
|---|---|---|
| one paragraph, or a cell of one (the cell for `w15` only) | silent, the value shown | silent, the value shown |
| two paragraphs | repaired, one paragraph of the value | silent, but one paragraph of the value, and **the next paragraph after the control is taken into it** |
| a cell of two | repaired, one paragraph of the value | silent, one paragraph of the value |

- So Word keeps one paragraph for every kind, and the second paragraph's text is lost each time.
- **A first paragraph that already shows the value makes no difference**, for a list or for `w15`. That is what a fill which wrote only the first left.
- **The rich-text one gives no warning.** `NEWVALUE` and the `After.` that followed the control are one paragraph in it in Word's save.
- Where one paragraph is kept from a cell of two, it has the last one's properties. The fill here keeps the first's, as docx4j's does.

### 73.3 The rule

It is the portfolio's policy, `../docx4j-portfolio/docs/bound_controls_round_more_than_one_value.md`, which Jason decided on 2026-12-30, P1 to P11 ("decisions
as recommended"), over docx4j's CR-106 and docx4j-python's CR-049 (sections 10 to 12). The code is the new `src/model/content/boundShapes.mts`.

- **Round more than one value's place: left as it is, both ways** (the policy's rule 3; `leftShapeOf`). `applyBindings` doesn't fill it, `updateFromContentControls`
  doesn't read it, nothing in it is deleted, and each call says so in `notes`. The bound controls inside it are filled and read on their own. That is a control round:
  - a row, or several cells;
  - a table of several cells (P1);
  - a table, of one cell too, with something beside it;
  - a cell that holds a table (P10);
  - other controls (P3).
- **A date, a list, a check box or a `w15:dataBinding` round a table of one cell** was skipped with no word of it, and now has a note too.
- **A container** isn't judged so. A repeating section and its items wrap rows by design, and are left with no note, as before.
- **Round one cell, or a table of one: a value's place.** The cell holds one paragraph, whatever the control's kind. The fill takes out the other paragraphs, lines
  of the old value (rule 2), and says how many went and whether they held text. The cell's and the paragraph's own properties stay.
- **An OpenDoPE position condition, `od:RptPosCon` in the tag, is no value.** Its XPath says for which of a repeat's items the content is kept (`position()=last()`).
  It isn't filled or read back, with no note, as docx4j has it, and the rules here for a bound cell don't apply to it: a second paragraph is taken there, as before.
- **The write-back reads the first paragraph** of a bound cell, the one a fill writes, so filling and writing back never changes the data.
- **A block control of any kind is cut to one paragraph** by the fill too, a list, a date and a `w15:dataBinding` to plain text included. Section 61.6 did so
  for plain text only, and the rest grew with each fill and write-back. So `setMapping` on a rich-text control of two paragraphs leaves one, where it kept both,
  as Word's own mapping does (check 35, 1b). A node holding a Word document as Flat OPC isn't plain text, and is as it was.
- **An edit in a value's place reaches the node, or is refused** with nothing changed, as in a bound block control (section 61). It goes for one cell, for a
  table of one cell and for a block control alike, tracked or not. A write that would give the control a second paragraph, or a table, is
  refused with section 61's errors, in a list, a combo box, a date and a check box bound by `w:dataBinding` as well.
- **An edit in a control left as it is** changes the document alone, as in a row. One that replaces the whole by one paragraph (`control.insertText('Replace')` over a
  table, `cell.value` over a cell holding one) makes it a value's place, and reaches the node.
- **A new column goes beside** a bound or `w:text` control round an edge cell, never into it. In a rich-text one it goes as before.
- **`setMapping` is refused** on a control round a row, several cells or a table, and round a cell of more than one paragraph. For a row and several cells
  that is so for every kind, `w15:dataBinding`'s rich text included, since nothing here or in docx4j fills one.
- **`xmlMapping.delete` takes `w:text` off** a control round a row, several cells or a table of more than one, which Word repairs unbound too.
- **`insertContentControl('PlainText')`** over a table of more than one cell is refused, for the same reason.
- **`type` reads `PlainText`** for a bound control round one cell, as it does for a bound block control, and `getContentControls({ types })` finds it so.

XHTML bound by the tag isn't plain text to Word, so the rule there is docx4j's `applyImportedContent`: round a cell the blocks go into the
cell, its properties kept; round a row the control is left, with a note, before anything is converted, so no style or list is added for it.
Word fragments (CR-005 section 11) already did both.

### 73.4 Block controls, changed with it

Three routes missed the node in a bound block control as well, and are fixed for both: `paragraph.text =`, `paragraph.delete` and `insertOoxml` of one paragraph.
`range.insertOoxml('Replace')` was the worst of them, since it left the node empty. A tracked `paragraph.insertOoxml('Replace')` put a second
paragraph beside the one it marked deleted, and is now refused, as `body.insertOoxml('Replace')` is there.

### 73.5 What wasn't changed

- **An edit in a control bound by `w15:dataBinding` to plain text.** `control.insertText` on a block one writes the node, but a paragraph's or a range's write doesn't until
  `updateFromContentControls` is called, and a second paragraph is accepted, which Word then drops on open with no warning (section 73.2). Word itself writes such a node as Flat OPC once the control is
  edited (check 35, 1e). The same in 0.9.0. **For Jason:** the smallest fix is section 61's, the text to the node and a second paragraph refused. *Done in section 75.*
- **`w15:dataBinding` round a row, several cells or a larger table** is left alone and refused a mapping, as `w:dataBinding` is. On a `w:text` control Word repairs it alike
  (docx4j-python's round cr049-d). The note doesn't say so, since not every kind was measured.
- **A bound block control of two paragraphs written back before any fill** still gives both, joined with a line feed (section 61's D4, Jason's decision).
- **A control in a text box** isn't reached by the binding, in either direction. Word fills it on open. docx4j-python's round cr049-w1 has five files.
- **An outer control whose only inner controls are OpenDoPE's own** (`od:condition`, `od:repeat`, ...) is left, with the note. The policy (P3) has it filled, as docx4j fills one after
  its processing. Nothing here processes a condition yet (CR-005 phase B), so filling it would delete one still to be decided.
- **`range.insertContentControl` inside a bound control, and `setMapping` on a control holding another,** are still taken (the policy's rule 8, owed). *Refused since section 75.*
- **A position condition in a browser** makes `applyBindings`, `updateFromContentControls` and `isMapped` throw, as in 0.9.0: `document.evaluate` refuses to give nodes for a
  true or false. In Node it selects nothing. *Fixed in section 74.*
- **Reading** (the text model) by the policy's rules 1, 2, 4 and 5 is CR-012 section 27's.
- **Deleting the column** of a bound cell leaves an empty control. Not measured.
- **`insertBreak('Line')`** in a single-line control still writes the break, where `insertText` drops one (section 60, F3). The node now follows it.
- **A `w:storeItemID` that names no part** on a control left as it is stays as it was, since nothing was bound.
- **A bookmark's, comment's or permission's marker** beside the paragraph of a bound plain-text block control goes with a fill (section 61.6), so one whose other half
  is outside the control is left with a start and no end. In every other kind, and in a cell, the marker stays. None of them stops a fill, as docx4j's did (its
  17.3.9; checked over 162 files). *Stays since section 77, which keeps those in the paragraph too.*

### 73.6 The tests

`test/bound-cells.test.mjs`, over the rounds' files, copied unedited with their checksums:

- **Filling** all 39 bound files of the rounds cr049-w0 and cr049-w2: 16 to one cell of one paragraph with Word's text, 23 left with a note. One differs from Word's
  own save: an empty node, where the prompt is shown (section 63's D8).
- **Each shape left,** 14 of them in six kinds each: the document and the node unchanged by both calls, and what the note says; the bound control inside one filled
  and written on its own; edits in one, tracked and not; a date, a list, a check box and a `w15:dataBinding` round a table of one cell.
- **A position condition** round each of eight shapes, by three XPaths.
- **Filling and writing back**, twice, on every bound file of the three rounds: no node changes, but a date to Word's stored form of the same date.
- **30 edits**, each in a bound cell, a table of one cell and a block control, untracked and tracked: the node is the text, or nothing changed.
- `cell.value`, `row.values` and `table.values`; text over a prompt by five routes; columns; every kind of mapping; `delete`; `PlainText` over a
  table; the comment on a paragraph that a cut takes.
- **The round `core-ts-bound-kinds`** (`test/bound-cells/kinds/`: what `build-kinds.mjs` wrote and Word's saves, with a SHA-1 manifest): each of the 21 files filled to what Word shows, what
  follows the control left where it is, and no growth; a second paragraph refused in every kind; a rich-text control of two paragraphs mapped, which leaves one; and a marker beside the paragraph kept.

`html-binding.test.mjs` has XHTML round a cell, two cells and a row. On `071c26b`, 23 of the two files' 35 tests fail.

**Against Word.** docx4j-python's own filled files for these shapes were opened silently by Word. This package's are the same control for control,
but for `true` where it writes `1`. For the kinds round's files, what is written here is the one-paragraph shape Word opened silently there. The files this
package makes haven't been opened in Word themselves.

The full suite passes 2,574 of 2,574 (Node 24), and the typecheck is clean.

## 74. A binding that stopped a whole document being filled: a position condition in a browser, an empty XHTML value, an XPath that can't be evaluated (2026-12-30)

**Found** while section 73 was checked against docx4j and docx4j-python. The portfolio's policy has it as rule 7: no shape stops the whole document. Jason, to "Shall I fix
those two faults now and show you the result before committing?": "yes"; and, shown it, to adding the third, found while the first was tested, and committing all three: "yes".

### 74.1 The defects

All three are older than section 73, and in 0.9.0. Each made `applyBindings` throw, so nothing in the document was bound.

- **An XPath that gives a value and no nodes, in a browser.** An OpenDoPE position condition (`od:RptPosCon`) has one, `position()=last()`. `document.evaluate` throws a
  type error where nodes are asked of a true or false, a number or text. The `xpath` package, which Node uses, gives the value, and `select` no nodes. So
  `applyBindings`, `updateFromContentControls` and `isMapped` failed in Chrome and Firefox alone, on docx4j's own `RptPosCon-issue690.docx` too. `FontoXPathEngine` failed in
  Node as well.
- **An XHTML-bound control (`od:ContentType`) whose node is empty.** The converter gave no blocks, and no blocks are no XML fragment. A comment or a script alone did the same.
  With linkedom's `parseHTML`, the parser these tests use, so did text with no tag in it, since it makes no document for one.
- **An XPath that can't be evaluated,** in Node and in a browser: one that is no XPath (`/a/b[`), one with a prefix no `w:prefixMappings` declares, or a binding with none.
  An XPaths part's entry with one did the same through the XHTML, picture and Word fragment passes.

### 74.2 The rule

- **`XPathEngine.select` answers no nodes** for a value that is none, in both engines. An expression that is no XPath, or one with a prefix nothing declares, throws as before.
- **A control whose XPath can't be evaluated is left as it is,** in both directions and by every pass, and `notes` gives the reason in the engine's words, as docx4j-python
  has it. An error of this package's own, an engine that isn't ready, says nothing about the XPath, and still throws.
- **A position condition is passed over before its XPath is looked at,** so one whose `w:storeItemID` names no part gives no note about the part.
- **An empty XHTML value shows the control's placeholder** in place of all the control held, as docx4j's `convertXHTML` does: one paragraph with no properties of the old
  content's, in a cell or a block-level control, or a run in a run-level one, with `w:showingPlcHdr`. The prompt is a text binding's (section 63, D8). It counts as updated, and
  needs no parser. White space alone is empty, and so is markup with nothing in it to show, which is an addition here.
- **Text with no tag in it is one paragraph** with every parser, as in a browser.

### 74.3 Not changed

- **`isMapped`, `customXmlNode` and `setMapping`** throw where the XPath can't be evaluated, with the engine's reason: each is a question about that one control.
- **What Word does** with a binding whose XPath can't be evaluated hasn't been measured.

### 74.4 The tests

- `bound-cells.test.mjs`: a condition, a number and text as the XPath of the document's first control, over the `xpath` package's own `document.evaluate`, which throws as a
  browser's does: the next control is filled, edited and written back. Three XPaths that can't be evaluated, a text control's and a picture's, over three engines, with the note.
- `xpath-fonto.test.mjs`: `select` in both engines.
- `html-binding.test.mjs`: four empty values, two parsers, a block, a run and a cell, each saved, read, and given a value again; an entry that can't be evaluated, in the three passes that read one.
- **In the browsers themselves,** headless Chrome 151 and Firefox 159, this package bundled, 15 documents, four of them docx4j's: `RptPosCon-issue690.docx` is filled with the same
  counts as in Node, where `00020fc` fails in both.

The full suite passes 2,581 of 2,581 (Node 24), and the typecheck is clean.

## 75. Bound controls: check boxes, Word's rich-text binding to text, and one control inside another (2026-12-30)

**Three rows of the portfolio's policy** (`../docx4j-portfolio/docs/bound_controls_round_more_than_one_value.md`, section 5; its rules 1, 2 and 8), left by section 73. Jason, to
"Shall I make those three changes now and show you the result before committing?": "yes".

### 75.1 What Word does

- **A check box** (docx4j-python's rounds `cr014-cb` and `cr049-d`, 28 files) is ticked for exactly `true` or `1`. `true` with nothing but line feeds beside it leaves the box
  as the document has it. Everything else unticks it: `TRUE`, `on`, `yes`, ` true `, an empty value. `applyBindings` ticked for `on`, `yes` and `true` in any case or between spaces.
- **Rich text bound by `w15:dataBinding` to a node holding text** (section 73.2, the round `core-ts-bound-kinds`) shows the text in one paragraph, and Word drops the rest without a word.
- **A control in a bound one** (docx4j-python's round `cr014-nc`) makes a file Word can't open without repairing it, and its repair deletes the inner one. In one bound by
  `w15:dataBinding` to text the inner one is dropped with no word (`w15-para`).

### 75.2 The rule

1. **A check box is ticked as Word ticks it** (`checkedBy`). One bound to `true` between line feeds is left as it stands, with a note, and counts as skipped. The write-back leaves data
   that gives the box its state already, `1` or `no` say, where it wrote `true` or `false` over it. So a fill and a write-back with nothing edited change no data, but for a box not
   ticked over `true` between line feeds, where the data becomes `false`.
2. **Rich text bound by `w15:dataBinding` to text is edited as a value** (`isW15BoundToText`), in a block, a paragraph or round one cell. An edit by a paragraph, a range or a cell
   reaches the node, where only `control.insertText` did. A second paragraph, a table or a paragraph's content of several is refused before anything changes. A line feed in the text is a line
   break in the document and a line feed in the data, as `control.insertText` wrote it before. The control still reads as rich text.
3. **Nothing puts a control in one bound to a value** (`refuseNestedControl`), at any depth and by either binding: `insertContentControl` on a body, a paragraph, a range or a point, and
   `insertOoxml` and `insertXml` of content holding one. **At the edge of a bound control in a paragraph the new one goes beside it.** It went inside, so that `getRange('End')` of a
   paragraph ending with a bound control made the shape Word repairs.
4. **`setMapping` refuses a control that holds another**, with nothing changed. docx4j-python takes a rich-text one, whose `w15:dataBinding` may name a document. Here the
   node is looked at: one holding a document is taken, and one holding text isn't.
5. **What takes one as before:** an unbound control, a repeating section and the other containers, an OpenDoPE position condition, and a control whose node holds a whole document (Flat OPC).

### 75.3 Found on the way, and fixed with it

- **A line feed in text put into a bound list, combo box or date** was refused after the text had gone in. It is refused first now, and so is a paragraph for one showing its placeholder,
  whose placeholder had gone already.
- **`control.insertText('Replace')` over a bound check box under tracking** deleted its text and then refused the new text.
- **A paragraph put in a bound control that holds none** didn't reach the data.

### 75.4 What wasn't changed

- **An explicit `w:richText` bound by `w15:dataBinding`.** Neither the fill nor the write-back takes one here, in docx4j or in docx4j-python, so an edit in one doesn't reach the data, and it takes a second
  paragraph. Controls made here, and those Word was run on, have no type element. `insertContentControl` and `setMapping` treat it as the untyped one.
- **Before `pkg.customXmlParts.load()`** what a `w15:dataBinding`'s node holds isn't known, and it may be a document: such a control takes anything until then.
- **A line feed in the data of a `w15:dataBinding`** is dropped by the fill, as in any single-line control (section 61), so a line break typed there is lost at the next fill. What Word shows for one hasn't been measured.
- **An unbound plain-text control holding another** is repaired by Word too (`cr014-nc`, `unbound-text-para` and `unbound-text-run`). Nothing refuses one here: the policy is about bound controls.
- **Reading.** The text model still gives a `w15:dataBinding`'s stored text, which is CR-012 section 27's.

### 75.5 The tests

- `bound-cells.test.mjs`: section 73's table of edits, 37 now, in a bound cell, table of one cell and block control, and in a `w15:dataBinding`'s cell and block, tracked and not; a rich-text
  control made here, mapped and edited, in a block and in a paragraph; what takes blocks and controls as before; twelve ways to put a control at or in a bound one, by both bindings, tracked and not,
  each saved and read again; `setMapping`; 25 check box values over a ticked and an unticked box, filled, written back and changed by hand.
- **The local documents, 3,410 files, 298 with bound controls,** filled and written back by `06293dc` and by this give the same documents, data and notes.
- **Random edits** on seven of the files, 560 documents of eight edits, tracked and not: no control in a bound one, no second paragraph and no parent link wrong, where `06293dc` leaves one of
  the first two in 181 of the 560. The data is up to date after each edit, a date's form aside. Two refusals had changed something already, both `Paragraph.insertOoxml('Replace')` on a paragraph
  marked deleted: older than this, and not changed.

The full suite passes 2,590 of 2,590 (Node 24), section 76's test among them, and the typecheck is clean.

## 76. An edit after a tracked replacement that never ended (2026-12-30)

**Found** by section 75's random edits, and fixed beside it. In 0.6.0 to 0.9.0 (run on the published 0.6.0 and 0.9.0; 0.5.0 ends).

With tracking on, `paragraph.text` set and then set again, or followed by `insertText` at the paragraph's start, looped for ever. `Paragraph.deleteText` read what held the deleted runs
after `tracker.del` had moved them into the `w:del`, so the `w:del`'s `PARENT` was itself, and the `w:ins` put after it was linked to the `w:del`. Every tracked deletion of ordinary text had
the wrong link, since `a67e036` (0.1.1). It mattered once an edit climbed the links from the inserted text, as it does since `6285dfa` (section 60), looking for the control the text is in.

What held the runs is read first now. The saved XML was never wrong, since a save doesn't read `PARENT`.

`tracking.test.mjs`: seven pairs of edits, one's own text and another author's insertion, with every link in the paragraph checked after each step, so that a wrong one fails before anything loops.

## 77. The bookmarks and comments among the text a fill replaces (2026-12-30)

**Asked by Jason 2026-12-30** ("make the bookmark fix"), after docx4j-python's Word round cr049-e measured what Word does (its CR-049 section 15.6).

### 77.1 The defect

`applyBindings` writes a control's value in place of the old text, and took every marker standing among it. So a bookmark round a control's text was lost at each fill, and a cross-reference to
it broken. Where the bookmark reached out of the control, one half was left without the other. A comment on the text lost its reference and kept its entry in the comments part. Nothing was said
of any of it. The same in 0.9.0. One real file here shows it: Word's own `_GoBack`, round a picture control (`check38/38b-handler-bound-word2010.docx`).

### 77.2 What Word does

Four of the round's inputs, each a plain-text block control whose text isn't its node's value, with Word 365's save. Both runs of each gave the same document.

| File | The marker | Word's save |
|---|---|---|
| `new-mark-inside` | a bookmark round all of the text | kept: its start just before the control, its end after the control's paragraph, inside the control |
| `new-mark-out` | a bookmark that starts in the control and ends in the next paragraph | kept: its start just before the control |
| `new-mark-round` | a bookmark on part of the text | gone |
| `new-mark-comment` | a comment on part of the text | gone: the range, the reference and the entry |

Word writes `w:displacedByCustomXml="next"` on each marker it moves there.

### 77.3 The rule

`liftMarkers` (`src/model/content/markers.mts`), run by every write that replaces what a control shows (`setBoundContent`: a text value, a check box's glyph, a picture, a placeholder) and by
the cut to one paragraph (section 73). For each pair of markers, a bookmark, a comment's range, a permission or a move's range:

- **Round all the text, or with one half outside the control: kept,** the start before the new value and the end after it. For a block control they go where Word puts them, with its attribute.
- **On part of the text, or at a point in it: gone, both halves.** `applyBindings` says which in `notes`: *the value took the place of the old text, and with it went the bookmark "part", on part of it*.
- **A comment whose reference is replaced goes whole,** with its entry, when the package is saved, as with any deletion here (section 54), and with a note.
- **A half with no other half anywhere** goes with the text.
- **Markers beside the paragraph** are no block, so they stay, and a bound plain-text block control keeps them now as every other kind did (section 73.5). It has to: Word's own save puts a kept bookmark's end there.
- **Plain text that shows the value already** is left as it is where a marker stands in it, since writing the same text again would only lose one on part of it. With no marker there it's written again, as before.

All four files are filled as Word saves them.

**The note for rich text bound by `w15:dataBinding` to text** round a row, several cells, a table, a cell holding a table or other controls now says that Word opens such a file without asking, and
deletes all the control holds but the value. The same round measured it (`new-w15r-*`). Before, the note said nothing of Word.

### 77.4 What isn't measured

Word was run on a bookmark and a comment in a plain-text block control. The same rule is used where it wasn't, so that no kind loses a marker silently or keeps half of a pair:

- A comment's range or a permission round all the text, or reaching out of it, its reference outside.
- A control in a line: both markers go beside the control. A cell or a table of one cell: beside the paragraph, in the cell.
- A list, a date, a check box, a picture and a `w15:dataBinding` to text.
- A marker in a control that shows its value already.

### 77.5 What wasn't changed

- **XHTML and Word fragments** (CR-005 sections 8 and 11) replace the control's content, and what stood among it still goes.
- **An edit** (`insertText`, `paragraph.text`) keeps or takes markers by its own rules (CR-014, checks 52 to 54).
- **docx4j and docx4j-python** lose these markers too. Both have the rule to take.

### 77.6 The tests

In `bound-cells.test.mjs`: the four files and Word's saves (`test/bound-cells/marks/`, copied unedited from the round's run a, named `mark-*`, with `SHA1SUMS`), each filled to Word's save marker for marker,
again after a save, and read back; 22 arrangements in a control in a line, each filled, emptied and given the text it shows; a bookmark round all and on part of the text in nine files of every kind and place; the
paragraph guard with a marker beside it; and the `w15` note. Section 73's test of the markers beside the paragraph takes the plain-text control in too. Five of these fail on `35d6812`.

3,423 local documents filled and written back by `35d6812` and by this, 311 with bound controls: 305 the same, five of the marker files changed as above, and the real file of 77.1 keeping its bookmark.

`tracking.test.mjs` gains the editor's case for section 76: a new control given `insertText('Replace')` twice on the same object under tracking read "XY" in 0.9.0.

## 78. A date control's date and its text, set together (2026-12-31)

Jason: "add a way to set the date and text together".

**Why.** `DatePickerContentControl.fullDate` sets `w:fullDate` and leaves the text. The round `objects-ts-malformed-dates-2` (Word 365, 47 files, each twice, controls not
bound to data; the objects package's CR-028 section 2.3) shows that Word's save goes by the text: it writes `w:fullDate` from what the control shows, whatever the
attribute held, and drops it where the text is no date. So a date set by `fullDate` alone is gone at Word's next save.

**`setDate(date)`** on `datePickerContentControl`, an extension (Office JS has nothing that sets a date):

- It sets `w:fullDate`, and the text in the control's `w:dateFormat` and language, `w:lid` else the document's, by the function `applyBindings` uses. The text model reads a
  linked control through the same function.
- With no `w:dateFormat` the text is Windows' short date for the language, from the table the date fields use (CR-012 section 36.4). The standard says "the default date
  format for the language"; Word hasn't been asked.
- The text goes in by `insertText('Replace')`, so it's tracked while changes are tracked, takes a placeholder's place, and reaches the node a bound control is bound to.
- The date's UTC fields are used, as `fullDate` has it (section 56).
- `setDate(undefined)` takes the date away and shows the placeholder. A linked control's node is emptied, or Word would show the old date again when it opens the file.
  While changes are tracked the text is a tracked deletion, and no placeholder is shown.
- An `Invalid Date` is refused, with nothing changed.

`fullDate` stays as it was, for a text that says the date already. Its documentation now says what Word does.

**A format that leaves something out:** Word would date the control from what the text says, so a time the format doesn't show goes at Word's next save.

**A format Word can't read back** loses the date at that save, and keeps the text (the round `core-ts-new-documents`, 2 January 2027, CR-042 section 11): one with a weekday in German or Korean, a Japanese era with its weekday, and the two Thai forms tried. A control linked to data
wasn't in the round.

**Left.** Text typed into a linked date control by `insertText` doesn't change its date, and the node is written from the date. So the node keeps the old date, and Word
shows that when it opens the file. As before; `setDate` is the way to change one.

Tests: `customxml.test.mjs`, a control in a line and round a paragraph, linked and not, five formats, two time zones, tracked, placeholder, cleared.

## 79. A field deleted in part, and an inserted last paragraph rejected, as Word 365 has them (2026-12-31)

Jason: "measure those 2 cases", then "yes", to following Word here in both.

### 79.1 A field with its begin or its end tracked as deleted

**The fault.** Accepting a `w:del` that holds a complex field's `begin` or `end`, but not all of the field, took only what was in it. What stayed was a field with one end: its code in
the document, which Word and the text model show as text (CR-012 section 36.9). Word writes such markup itself: `\* MERGEFORMAT` left undeleted between two deleted runs. 0.6.0 to 0.9.0 have the fault.

**Word 365** (four rounds, 2026-12-31, build 20326.20440: wd116, the portfolio's; cr043-mp1 and cr043-mf1, docx4j's; core-ts-field-spans, this package's) deletes the field whole when either
mark is deleted. Its Reject All brings it all back. With both marks left, a deletion of part of the code takes that part alone.

| The field | Word's Accept All |
|---|---|
| in one paragraph | code and result go, deleted or not |
| over several paragraphs | everything from the `begin` to the `end` goes, whole paragraphs too. What is left either side is one paragraph, in the last one's properties, its mark deleted or not |
| a table, a block control or a section break inside | goes with it |
| all in one cell, one control or one text box | the same, one paragraph left in it |
| a table of contents in its control, its last `end` deleted | the heading and one empty paragraph stay |
| its ends in different places (two cells; a cell and after the table; before a table and a cell; a control and after it) | one paragraph too, the table's row or the table going, a control becoming one in the line |

**Now** `PartlyDeletedField` (`partlyDeletedFields.mts`, docx4j's class of that name, its `7a1b293e4`) finds such a field from the deletion that holds its mark, and accepting that deletion takes all of it: by
Accept All, one author's, or `TrackedChange.accept()` alone. The accepted view reads as the resolved document does, and in the markup view the field's result is deleted text (`{--Table 1--}`).

**The last row is left as it was**: only what is in the deletion goes. Word was asked about tables of one and two cells and one control, which isn't enough to say what goes in a larger table. No local document has one.
In the accepted view the code of such a field stays hidden, and the resolved document shows it. Word refuses to open a file whose field ends in a block control, a control in the line or a link it did not begin in.

**Not measured:** a field deleted whole but for the paragraph marks between. Its paragraphs are joined, as docx4j joins them; before, an empty paragraph stayed for each.

**One change at a time** can come out differently from Accept All in a document with a deleted mark before a table: the field's first paragraph then joins the table's first cell (section 55, check 54), and the
field's ends are in different places by the time its deletion is accepted. Accept All takes the fields first.

### 79.2 An inserted last paragraph, rejected

Word's round core-ts-last-mark (16 files, Accept All and Reject All of each). There is no paragraph after it to join.

| The container | Nothing left in it | Text left in it |
|---|---|---|
| the body, after a paragraph or a table | it goes | it stays, with no paragraph properties |
| a text box | it goes | the same |
| a table cell | one empty paragraph stays, with its properties | it stays, with its properties |
| a content control | one empty paragraph stays, bare | it stays, bare |

Before, it was joined into the paragraph before it, which put text left in it there, and took the last paragraph of a cell or a control. Now it is judged when everything else in the resolution is done
(`settleEndParagraph`), since a paragraph after it may go too. The original view has the same (`ResolvedView.planEnd`).

A header, a footer, a note and a comment follow the text box's rule. Word wasn't asked; docx4j (`2ad9245bb`) leaves those as they were.

**A mark and its text tracked by two authors, a block control next.** The mark was resolved first, its paragraph still holding text, so the emptied paragraph stayed; with one author for both it went (check 54 case 9). It goes now either way
(`settleBeforeControl`), as the views already read it. Old for Accept All; for Reject All it would have come with this section. docx4j leaves the empty paragraph.

**What a caller sees:** a paragraph this package adds under tracking at the end of a cell or a control, then rejected, leaves an empty paragraph, as the same markup does in Word.

### 79.3 Checked

- `partly-deleted-field.test.mjs`: 43 files of the four rounds, 86 resolutions, 78 of them Word's saves paragraph for paragraph and each view its resolved copy. The other eight are the last row of 79.1's table, pinned as they
  come out here. Eleven of the files again through the Word shim's `acceptAll` and `rejectAll`. docx4j's `PartlyDeletedFieldTest` mirrored.
- `last-paragraph.test.mjs`: the 16 files, all 32 resolutions Word's; docx4j's `RejectedLastParagraphTest` mirrored.
- The rounds' files are in `test/partly-deleted-fields/` and `test/last-paragraph/`, copied unedited with `SHA1SUMS`.
- **14,000 random documents** (fields nested, unclosed and crossing cells and controls, with tracked runs and marks by one or two authors), accepted and rejected: 28,000 readings. A view differs from its resolved copy in 140,
  nearly all of them a field whose ends are in different places, whose code the copy shows. The other few put a paragraph before a nested table a line apart, as before. On one of the three sets the build before had 2,871 in 8,000.
  Against docx4j `7a1b293e4`, 95 of the 28,000 differ: 68 by the empty paragraph above, the rest by such a field, of which docx4j takes the code when both its marks are deleted.
- **1,685 local documents** read in four ways, and inspected: no text, warning or finding moves.
