# CR-012: The text model: docx4j CR-046's text extraction (views, scope, plain text, Markdown, the block model), held to the specification's conformance suite

**Status:** Proposed 2026-10-19, at Jason's request ("open a text-model CR here (That would be
CR-012)"), on docx4j CR-046 phase 4's hand-off (the docx4j session, 2026-10-18). Decisions D1 to D9
(section 6) were taken by Jason on 2026-10-21, all as recommended ("CR-012 all decisions as
recommended"; section 6.1). Phases 0 and 1 implemented 2026-10-21 (Jason: "do CR-012 phases 0 and
1"), released in 0.6.0: the suite copied from docx4j `198d015a3` (WD 0.28's) with its runner and the agreement
test's, every row pending (section 13); REQ-510's level owner in the `Emulator` (section 14). Phase 2
implemented 2026-10-21 (Jason: "start CR-012 phase 2"), released in 0.6.0: the plain-text model, `Texts.of` and the
block model in `src/model/text/`, its views a plan over the unresolved tree (`ResolvedView`), held to the
suite's 735 rows it claims and the agreement test's 588 comparisons with no difference (section 15). Phase 3
implemented 2026-10-21 (Jason: "start CR-012 phase 3"), released in 0.6.0: Markdown, `MarkdownExporter` with
`blocks`, docx4j's `WmlToMarkdown` over the block model and a port of commonmark-java's renderer, so the
Markdown is docx4j's byte for byte; 786 suite rows pass, and 1,320 of 1,420 exports over `test/` equal
docx4j's, the rest differing only where phase 5 or REQ-303 does (section 16). Phase 4 implemented
2026-10-21 (Jason: "start CR-012 phase 4"), released in 0.6.0: the readers, `Paragraph.text` and `search` in
Office JS's characters and rules in Word's default view, equal to Word 365's answers on checks 48, 48b and 51;
ED-009's branch content read and edited; text boxes at `textbox:` addresses, read-only; `pkg.paragraphAt`
over notes and comments; `outline()` on the model and async (the editor asked, Jason chose); three defects
in 0.5.0 found and fixed (section 17). Section 17.13 implemented 2026-10-21 (Jason: "do CR-012 section 17.13"),
released in 0.6.0: the editor's outline per block, `Body.outline(options, context, { blocks })`, each block's
entries as the whole outline gives them (`joined` on an entry, the fields open where a block begins), 0.1 ms
a block under a context; the plan's text-box walk pruned, 97 to 39 ms on `ms-docx-250`. Word
check 48, run 2026-10-21, widens D6 (section 6.2): `Paragraph.text` and `search` follow Office JS in
all of it, in Word's default view, Simple Markup with hidden text not shown (Jason, the same day, after
check 48b). D2 starts from his decision of 2026-10-19, that the
Office JS readers keep calling the objects package's `textOf` and that it is not deprecated. It
takes over CR-010's text-box view (D8), the U+0002 rule (section 12.6) and the read-time
`mce.branches_differ` warning (section 14.7). The editor reviewed it the same day (section 11), and
its asks are in section 4.4. Section 12 (2026-10-20) takes the editor's ED-009 rule for run content
in a kept `mc:AlternateContent`, reading and editing, as the editor asked (Jason: "do as the editor
asks re Q1, Q2"), in phase 4. It also records a defect in 0.5.0 that the rule closes: edits over a
paragraph-level element's text land outside it. Until then such an edit throws `NotSupportedError`
(section 12.4, Jason: "yes to all 3 questions"), implemented 2026-10-20 and superseded by phase 4 before any release (0.6.0 has phase 4's form, not the refusal),
which reads and edits the branch (section 17.3). Sections 18 and 19 (2026-10-22, from check 53) proposed, to schedule later: a control showing its placeholder reads as empty, and a deleted paragraph mark reads as nothing, in Word's default view. What each left to measure is in check 58, written and run 2026-10-23 (Jason: "one check 58 first"); both implemented the same day to its answers (section 18.1), released in 0.6.0. Phase 6 implemented 2026-10-23 (Jason: "move this repo's parity test setup to the 17.3.4 release and cut CR-012's block-model goldens from that release"), committed `2db03f3`: the parity on the docx4j 17.3.4 release with no answer moved, and `TextHarness`'s 282 goldens, four readings of every document under `test/fixtures/` and `test/text-extraction/`, at zero differences outside the content phase 5 and REQ-303 govern; one defect found and fixed, a picture's `descr` and `title` where the element has none (section 20). Section 21 (2026-10-23, docx4j CR-056's hand-off; Jason: "yes, do it before the next release; as a CR-012 section"): the Markdown writes a link whose target's scheme isn't allowed (`javascript:`) as its text, with no link, as docx4j's does since `84ee9741c`; implemented the same day. Section 21.1 (docx4j `30fb41024`, WD 0.33's REQ-703): a CriticMarkup marker's author and date are written as text, escaped, not raw with the braces; implemented the same day. Section 21.2 (2026-10-23, from docx4j-python's review): a target refused once its character references are decoded (`javascript&#58;`), in `LinkTargets.isSafe`, as docx4j fixed it the same day. Section 33 (2026-12-29, docx4j `0a0b8e703`, WD 0.111 and 0.112; Jason: "yes"): list labels in the text by default, struck text between `~~` in plain text too, and each view reading the formatting its resolved document has; the default text output changes; the text goldens cut again from that commit; implemented the same day, released in 0.10.0 (2027-01-02). Section 34 (2026-12-29; Jason: "do the 2 fixes"): `listLabels()` and `listString` don't count a paragraph tracked as deleted, as Office JS (the Word round `core-ts-delcount-labels`), and Markdown writes a list label in a table cell (docx4j `c76369b03`); implemented the same day, released in 0.10.0 (2027-01-02); the `markup` view's count is section 35. Section 35 (2026-12-29, docx4j `b07c6ff2e`, WD 0.113; Jason: "yes"): in the `markup` view a deleted or moved-away paragraph has its number in the original and any other its accepted number, as Word prints them; implemented the same day, released in 0.10.0 (2027-01-02). Section 27 (proposed 2026-11-02; Jason, 2026-12-30: "yes"): a linked control reads as Word shows it, every type of it, by the portfolio's policy, and a repeating section as an item for each node, held to docx4j `4f78b9c15`, whose five moved goldens are taken; what `repair: 'word'` reads there it doesn't yet fill or save; and a table of hundreds of linked rows is read and filled in under a second, not minutes; implemented 2026-12-30, released in 0.10.0 (2027-01-02). Phase 5 in part (section 36; Jason, 2026-12-30: "now build the parts of CR-012 phase 5 which aren't blocked"): 5a (`fields: update`), 5b (equations as LaTeX), 5c's SmartArt and 5e's plain-text and WordprocessingML chunks, held to docx4j `4f78b9c15`; implemented 2026-12-30, released in 0.10.0 (2027-01-02); 5c's charts wait on CR-009 and 5d (embedded packages) on section 22's D2 and D3. The default text output changes: an equation is LaTeX, and SmartArt and such chunks are read. Section 39 (WD REQ-529's two warnings for a field that shows an error, `field.error_result` and `field.differs_from_word`) implemented 2027-01-02, released in 0.10.0 (2027-01-02).

## 1. Why

The text extraction specification (portfolio `docs/text_extraction_specification_wd.md`, WD 0.16,
`dae90bf`, 2026-10-19) says what text a document holds:
- which branch of an `mc:AlternateContent` is read;
- the three revision views;
- which stories are read and in what order;
- how characters, tables, fields, notes, hidden text, text boxes and embedded content become text;
- the plain-text, Markdown and block-model forms.

docx4j implements it as its CR-046 (done 2026-10-18 for 17.3.4: `org.docx4j.model.text`, 27 files).
docx4j-python's CR-011 ports it, proposed. The specification becomes 1.0 when three implementations
pass its conformance suite. This package is meant to be one of them (the paper's section 10).

This package has no text model in the specification's sense. It has two text readers, and neither
is one:
- **The objects package's `textOf`**, docx4j `TextUtils`'s counterpart. It reads the accepted view
  only and joins paragraphs with `\n`. It reads no text box and no note, keeps hidden text, and has
  no notion of fields beyond their results. Its `mc:AlternateContent` choice uses its own prefix
  set (`CONVENTIONAL_PREFIXES`), not `UNDERSTOOD_PREFIXES`.
- **`segmentsOf`** (`src/model/content/tree.mts`). It reads one paragraph's runs in the accepted or
  original view. It has no `markup` view, doesn't join a paragraph across a deleted mark, and
  doesn't enter a text box.

The paper's section 1 table records what that costs today:
- `Body.text` is accepted only, doesn't join a deleted mark, reads no text boxes, emits nothing for
  math, and has no notes;
- a cell is a line.

The editor's ED-008 (proposed) is to put the model's options on its `outline`, `find`, `read` and
`extract_text` verbs, and it has "no text model of its own". It depends on this CR.

## 2. What docx4j built (read 2026-10-19, docx4j `VERSION_17_3_4` at `3dcbb3764`, unpushed)

- **The facade, `Texts`:**
  - `of(pkg[, TextOptions])`, plus overloads for one part (main, header or footer) and for a content
    object;
  - `ofResolved(pkg, opts)`, the copy route of the agreement test;
  - `plainText(pkg, opts)`;
  - `normalize(text)`, REQ-1201's normalisation.
- **The walk,** `Extractor`: one walk does the four layers (resolve, view, scope, serialise) in
  REQ-201's order.
- **`TextView`:** `ACCEPTED` (the default), `ORIGINAL` and `MARKUP`.
- **`TextOptions`:** the specification's section 10 names, through `of(Map)` and `set(name, value)`.
  The defaults:

  | Option | Default |
  |---|---|
  | `view` | `accepted` |
  | `include` | none (it takes `headers`, `footers`, `comments`, `glossary`) |
  | `text_boxes`, `notes`, `note_references`, `placeholders`, `charts`, `smartart`, `altchunks`, `warnings` | true |
  | `comments`, `hidden`, `field_codes`, `toc`, `list_labels`, `embedded`, `alt_text`, `metadata`, `page_markers` | false |
  | `fields` | `cached` (or `update`) |
  | `bindings` | `bound` (or `surface`) |
  | `symbols` | `asis` |
  | `math` | `latex` |
  | `tables` | `auto` (or `tsv`, `grid`) |
  | `markup_detail` | `type` |
  | `layout` | `none` (or `indent`) |

  It refuses `symbols: unicode` and `math: unicodemath`, naming REQ-1001.
- **The result, `TextResult`:** `blocks`, `comments`, `warnings`, `metadata` and `options`.
  - A `TextBlock` is a paragraph, table or chart. Its story is main, text box, footnote, endnote,
    header, footer, comment, glossary, SmartArt or embedded.
  - A block carries:
    - address and paraId, style, runs, fields, rows;
    - the hidden, placeholder and decorative flags, and the revision count;
    - indents and alignment;
    - `listLabel`, outline level, and `TextNumbering` (`numId`, `level`, `format`, `levelText`,
      `start`, `value`, `abstractNumId`);
    - for a note, its type, number and id; for a chart, its title, header, rows and description.
  - A `TextRun` is text, a field code, a note reference or mark, a comment reference, a list label,
    an image, an object or a page marker. In the markup view it carries
    `TextRevision{type, author, date}`.
  - `TextWarning{kind, address, branch, contentType, partName}` has six kinds:
    `mce.branches_differ`, `field.no_result`, `sdt.binding_differs`, `altchunk.not_expanded`,
    `content.not_read` and `image.not_described`.
- **Serialisers:**
  - `PlainText.of(result)`;
  - Markdown in `docx4j-markdown`'s `MarkdownExporter.export(result[, pkg])`;
  - HTML and FO take a `TextView` setting, not the result;
  - JSON is in docx4j-mcp only.
- **Elsewhere in docx4j:**
  - `McPurpose.TEXT` and `McSelection.selectedBranch`;
  - the published understood set, `docx4j-core/src/main/resources/org/docx4j/jaxb/understood-namespaces.txt`;
  - `ResolvedView`, the accepted and original rules;
  - `OmmlToLatex`, moved into core.
- **`TextUtils`** is deprecated with its output unchanged (CR-046 section 2.7). No shipped reader
  uses it.
- **What needs the engine:**
  - **Hidden text** (REQ-507): through `PropertyResolver.getEffectiveRPr` and
    `getEffectiveParagraphMarkRPr`.
  - **`fields: update`** (REQ-506): `FieldValues`, over `FieldUpdater`'s resolvers and
    `FormattingSwitchHelper`.
  - **List labels** (REQ-510): `Emulator.getNumber` per story, and `Emulator.levelStyleId` for
    ownership (`d9acdf5e2`).
  - **Embedded content** (REQ-512): xlsx4j's `DataFormatter` for a sheet's used range, pptx4j for
    slides, and `Ole10Native` for a `.txt` package.
  - **The TOC** (REQ-520), and **notes**, numbered in reference order with footnotes and endnotes
    apart.
  - **Text boxes** after their anchor, from the TEXT branch.
- **The suite** (`docx4j-core-tests/src/test/resources/text-extraction/`):
  - Fixtures in `phase0/`:
    - `extraction-probe.docx`: cases 1 to 49, 53 and 54;
    - `extraction-probe-external.docm`: cases 50 to 52;
    - `extraction-probe-structure.docx`: cases 55 to 57.
  - Twelve goldens: per fixture, `.accepted.txt`, `.original.txt`, `.markup.txt` and `.md`.
  - Five TSVs:

    | File | Rows |
    |---|---|
    | `expected-tokens.tsv` | 188 |
    | `case-statements.tsv` | 57 |
    | `expected-findings.tsv` | 26 |
    | `expected-order.tsv` | 2 |
    | `goldens.tsv` | 12 |

  - `GOLDENS.md` is the adapter contract: a scenario's options are `; `-separated and each needs its
    statement, and a `default` golden needs "xhtml importer absent".
  - The engine contract is `ExtractionConformance.Engine`:
    `implementedStatements()` and `extract(fixture, view, scenario, format)`, returning
    `{text, findings}`.
  - A row whose statements aren't all implemented is pending.
  - docx4j's own run: 972 pass, 0 fail, 51 pending. 42 of the pending need the inspector and 9 an
    XHTML importer.
- **`ViewAgreementTest`** runs over the 128 CR-043 fixtures (`revisions/`) and the 13
  `text-extraction` documents. For the accepted and original views, in the default scope and with
  everything included, it requires the walk's plain text to equal, exactly, the text of a copy
  resolved by `TrackedChanges.acceptAll` or `rejectAll`.
- **`LevelOwnerTest`** holds three Word-checked documents, with Word's labels read off its PDFs.

## 3. What this package has to build on

- **The engine:**
  - `PropertyResolver.getEffectiveRPr(rPr, pPr?, cellContext?)` resolves `w:vanish` through the
    style chain as a toggle, and `getEffectiveParagraphMarkRPr` resolves the mark;
  - the `Emulator`, with per-story `NumberingStates` (`walkStory` in `List.mts`);
  - `cellContextOf`;
  - `selectedBranchOf`, CR-010's reading rule.
- **Stories:**
  - `revisedStories()`, which gives docx4j's order: main, each footnote, each endnote, each comment,
    then the headers and footers;
  - `main.headerParts` and `footerParts`;
  - `footnotesPart`, `endnotesPart` and `commentsPart`;
  - `glossaryDocumentPart`, which is unread today.
- **Package-level verbs:**
  - `pkg.clone()`;
  - `pkg.acceptAllRevisions()` and `rejectAllRevisions()` over every story. These are the agreement
    test's copy route.
- **Private reads.** `XmlPart.readContents()` reads a part without marking it unmarshalled. A save
  after extraction then stays byte-identical, which is what REQ-204 ("never modify the package")
  means here.
- **Parts and readers that exist but don't do what the model needs:**
  - `AlternativeFormatInputPart`, `EmbeddedPackagePart`, `OleObjectBinaryPart` and
    `GlossaryDocumentPart` exist as classes. Nothing reads them.
  - Field codes are not parsed anywhere. `instrText` has no text, and `fldSimple` is a run holder,
    so every reader sees a field's result.
  - Nothing reads note numbers.
- **The understood set.** `UNDERSTOOD_NAMESPACES` holds 107 URIs, exactly the first 107 of docx4j's
  published 118, in order (measured 2026-10-19). The other 11 are:
  - WordprocessingML's `sdtdatahash`, `word16du` and `sdtformatlock`;
  - `drawing/2016/11/diagram`;
  - SpreadsheetML's `ac` and six revision namespaces.

  Readers match `Requires` by prefix (`UNDERSTOOD_PREFIXES`). The object tree keeps no namespace
  declarations in scope, so the prefix is all there is.
- **Strict documents** are not converted (CR-001 section 17.6).
- **Addresses** (CR-002 section 3.3):
  - `body/3`, `body/3/1/0/2`, `header:rId3/0`, a paraId, or `{contains}`.
  - `pkg.paragraphAt` resolves `body`, `header:` and `footer:` only. A `footnote:`, `endnote:` or
    `comment:` address gives undefined, although the bodies carry those prefixes.
  - There is no `textbox:`.
- **What Word was seen to do** (check 42, Word 16.0.20326.20232):
  - Office JS's `body.paragraphs` leaves a text box out, and so does `body.text`.
  - Each footnote or endnote reference reads as U+0002 in `paragraph.text`. A comment reference
    reads as nothing.
  - Here `Paragraph.text` gives nothing for either.
  - Hidden text in Office JS's `text` has not been measured.

## 4. Proposal

### 4.1 The model

A module `src/model/text/` (docx4j's `org.docx4j.model.text`), exported from `./model` and `.`:

```ts
const result = await Texts.of(pkg, { view: 'markup', include: ['headers', 'footers'], hidden: true });
result.blocks;    // TextBlock[]: address, paraId, story, style, runs, rows, numbering, flags
result.warnings;  // TextWarning[]: mce.branches_differ, field.no_result, ...
PlainText.of(result);           // REQ-701: the plain text
MarkdownExporter.export(result); // REQ-703 and REQ-704
```

The overloads (section 4.4): `Texts.of(part, options?, context?)`, for a main, header, footer, notes
or comments part, and `Texts.of(pkg, content, options?, context?)`, for a content object.

- **`Texts.of` is async**, because parts unmarshal lazily. Every part it reads that wasn't already
  unmarshalled is read privately, so the package is unchanged (REQ-204).
- **`Texts.ofResolved(pkg, options)`** is the copy route: `clone()`, then `acceptAllRevisions()` or
  `rejectAllRevisions()`, then a walk with no view logic.
- **The walk** is one pass in REQ-201's order. Concretely:
  1. The branch is `selectedBranchOf`'s (REQ-301 to 305), so the text model and the content API read
     the same branch.
  2. The view is a walk over revision holders, with the paragraph join at a deleted mark (REQ-402
     to 405).
  3. The scope (REQ-501 to 520):
     - the main story, with text boxes after their anchor;
     - footnotes, then endnotes;
     - headers, footers, comments and the glossary under `include`;
     - notes as `[n]`;
     - hidden text out by the effective `w:vanish`;
     - fields cached or as codes, and the TOC under `toc`;
     - placeholders and bindings, images, properties;
     - tables per REQ-605.
  4. The characters per REQ-601 to 606, with no trimming.
- **The result and its parts** use docx4j's names: `TextResult`, `TextBlock`, `TextRun`, `TextRow`,
  `TextCell`, `TextField`, `TextNumbering`, `TextRevision`, `TextWarning` and `ImageDescriber`. Their
  fields are camelCase, and the block model's JSON (REQ-706) is the same objects.
- **Options** take the specification's section 10 names verbatim (D1). An option this package
  doesn't implement yet is refused with the statement named (REQ-1001). Section 5 lists them.
- **The read-time `mce.branches_differ`** (from CR-010 section 14.7) is a warning of the walk.
  - It compares the branches' text under the view and the hidden rule, so a branch whose only
    difference is hidden or deleted text no longer warns.
  - Math compares by its own rule, so the equation CR-010 section 9.2 recorded (an OMML Choice
    against its linear Fallback) is no longer a false positive.
  - Load's warning stays as it is.
  - *Superseded 2026-10-21 (section 15.6, item 2): Jason ruled docx4j's rule for WD 0.29, every `w:t`,
    `m:t` and `a:t` whatever the view, hidden text included. The equation is a workbook's, which the
    text model doesn't read.*
- **The understood set** is published as `UNDERSTOOD_NAMESPACES` (REQ-306). Since CR-010 section 15
  the readers also count `READ_ONLY_UNDERSTOOD_NAMESPACES`, and the walk takes `selectedBranchOf`'s
  branch, so the extractor's set is the two together. A test asserts it against docx4j's list.
  - It equals 111 of the list's 118 URIs: the first 107, then lines 109 to 112 (`w16sdtdh`, `w16du`,
    `w16sdtfl` and `x14ac`), which Word 365 understands.
  - Phase 0 measured, over the corpus, whether any `mc:Choice` requires one of the other 7. None
    does (section 13.4), so the 7 are documented as the difference, and a test names them.
  - Had one done, adding it to the readers would have needed a Word check, and adding it to load
    CLAUDE.md's round-trip test first.
  - REQ-303's prefix table is documented as this package's matching.

### 4.2 What the existing readers do (D2 and D3)

| Reader | After this CR |
|---|---|
| `Paragraph.text`, `Body.text`, `Range.text`, `Table.text`, `TableCell.text`/`value` and `values`, `ContentControl.text`, `Comment.content`, `TrackedChange.text`, `search`, `replaceText`, and `getText({ view })` | Office JS's text, unchanged: `textOf` and `segmentsOf`, held to Word checks. Documented as not the text model (D2). |
| `Body.outline()`, `pkg.outline()` | The text model's blocks (D3). The paragraph text is the model's. A text box's paragraphs are listed after their anchor, flagged and addressed `body/3/textbox:0/1`. It takes `TextOptions`. |
| `Body.listLabels()`, `ListItem.listString` | The Emulator, with REQ-510's level ownership (D9). |

### 4.3 Addresses (D4 and D5)

REQ-519's segment kinds after the anchoring paragraph's address:
- `body/3/textbox:0/1` (legacy WordArt too);
- `body/3/chart:0`;
- `body/3/smartart:0/1`;
- `body/3/object:0/…` and `body/7/altchunk:0/…`, each followed by the inner address (`body/0`,
  `sheet:0`, `sheet:0/table`, `slide:0/2`);
- `glossary:0/1`.

They are the block model's addresses. Under D4:
- `paragraphAt`, `elementAt` and `addressOf` accept `textbox:`;
- `pkg.paragraphAt` resolves `footnote:`, `endnote:` and `comment:` as well, which it doesn't today.

A `Paragraph` at a text-box address reads the selected branch's `w:txbxContent`. Under D5 its
mutators throw `NotSupportedError` in this CR.

### 4.4 What the editor's review adds (section 11)

- **Source references.** Under D2, a block's text and `Paragraph.text` differ: hidden text, `[n]`, a
  joined mark, a text box. So a span counted in `Paragraph.text`, which is what the editor's verbs
  take, isn't an offset in the block.
  - Each `TextBlock` carries `source`: its paragraph's element. A joined block's `source` is the
    first paragraph, as its paraId is (REQ-405).
  - Each `TextRun` carries `source`: its run element and paragraph. Where the run contributes to
    Office JS's text it also carries `officeOffset`, its offset in that paragraph's
    `Paragraph.text`.
  - A run only the model writes has no `officeOffset`. That covers a `[n]`, a list label, a page
    marker and a field code.
  - Text that `Paragraph.text` holds and the model leaves out, such as hidden text, is the gap
    between two runs' offsets. So a hit in a block maps back to a span, or is known not to be one.
  - These fields are not part of the block model's JSON (REQ-706), which holds no tree objects.
- **The overloads, and one context.**
  - `Texts.of(part, …)` reads one story part, and `Texts.of(pkg, content, …)` reads a content object.
  - What a story needs from the rest of the document is a `TextContext`:
    - the note references' order, for `[n]`;
    - the numbering states per story, for labels and `value`;
    - the bookmarks, for `fields: update`.
  - `Texts.contextOf(pkg)` builds one. A call given a context uses it, and a call without one builds
    its own.
  - `TextResult.concat(…)` assembles several calls' results into one, in the order given.
  - Phase 2 ships all three forms.
  - The editor's session exports only the main story before its reads. Reading a header or a note
    through the part overload then reads the part as the session holds it, if the editor has
    exported it. Flushing its stories is the editor's own work.
- **Markdown per block.** `MarkdownExporter.blocks(result)` returns the front matter apart, and each
  block with its Markdown. `export` joins them. The editor writes an address comment before each
  block and caps the result, and its own writer goes (ED-008 P3).
- **Cost, measured.** Phase 2 measures `Texts.of` on the editor's 255-page benchmark,
  `ms-docx-250.docx` (375,340 bytes, in the editor's repository at
  `packages/editor-model/test/fixtures/large/`). A read at an address goes through the
  content-object overload and doesn't walk the whole document.
  - The file is Microsoft's [MS-DOCX] specification saved as a Word document, its body doubled.
    Whether it may ship in a public repository is an open question for Jason, which the editor's
    CLAUDE.md records.
  - Jason, 2026-10-21, by way of the editor's session: it may not be committed here. So phase 2
    reads it by path from the editor's checkout, a test over it skips where the file is absent, and
    nothing of its content goes into a golden or a snapshot here.
- **D6 and check 48.** The result goes to the editor. If `Paragraph.text` gains U+0002, every span
  in a paragraph with a note reference moves by one character per reference, so the editor changes
  its own `paragraphText` in the same install.

## 5. What this package claims, and what stays pending (D7)

The specification's conformance classes (section 12.1) are claimed separately. This CR claims:
- the plain-text extractor (sections 2 to 6, 7.1, 7.5 and 8);
- the Markdown extractor (with 7.2);
- the block-model extractor (with 7.4).

It doesn't claim the inspector (section 9), which docx4j hasn't built either.

Declared as not implemented when phase 3 lands, each pending in the suite until its phase:

| Statement | What it needs | Phase |
|---|---|---|
| REQ-506 `fields: update` | field-code parsing, the property and bookmark resolvers, the `\@` and `\#` switches (docx4j `FieldUpdater`, `FormattingSwitchHelper`) | 5a, implemented 2026-12-30 (section 36.4) |
| REQ-604 math as LaTeX | a port of `OmmlToLatex`. Until then the walk writes each equation's `m:t` text inside the delimiters, REQ-604's form for an equation that can't be converted, and the statement stays pending | 5b, implemented 2026-12-30 (section 36.1) |
| REQ-511 charts | `ChartTable` and `ChartDescription`: this package's CR-009, docx4j CR-047's 33 goldens | 5c, after CR-009 |
| REQ-511 SmartArt | the data part's text | 5c, implemented 2026-12-30 (section 36.2) |
| REQ-512 embedded | a docx through the model, a pptx's slides, an xlsx's used range through its number formats (a formatter port) | 5d |
| REQ-513 altChunk | text and docx/Flat OPC chunks. XHTML, MHT and HTML chunks need an importer. The adapter advertises "xhtml importer absent", as the goldens were cut | 5e, implemented 2026-12-30 but for those (section 36.3) |
| REQ-203 Strict | a conversion on load, which CR-001 section 17.6 left out | not in this CR |
| `symbols: unicode`, `math: unicodemath` | refused, as docx4j refuses them | not in this CR |

## 6. Decisions (taken 2026-10-21, all as recommended)

1. **D1, the names.** Recommended:
   - docx4j's class names (`Texts`, `TextOptions`, `TextResult`, `PlainText`, `MarkdownExporter`),
     in `src/model/text/`;
   - options keyed by the specification's section 10 names verbatim (`note_references`,
     `field_codes`), not camelCase.

   The verbatim keys let the suite's scenarios, the editor's ED-008 and the MCP tools pass options
   through unchanged. docx4j-python takes the same names (its CR-011 Q1). This is a recorded
   departure from CLAUDE.md's camelCase rule.
2. **D2, the Office JS readers stay Office JS's.** This follows Jason's decision of 2026-10-19
   ("we may continue to call objects textOf as it is (meaning it wont be deprecated)").
   - Every reader in section 4.2's first row keeps what Office JS returns, held to Word checks, and
     is documented as not the text model.
   - **That conflicts with REQ-202.** It says every shipped text reader goes through the same four
     layers, and only a getter that is deprecated, documented and unused may stay outside.
   - Recommended: ask the specification for an exemption for a reader whose contract is another API
     an implementation emulates (Office JS's `paragraph.text`), documented as that API's text.
     Claim REQ-202 for every reader that has no such contract.
   - The alternative, the model behind `Paragraph.text`, would make `text` disagree with what Word's
     own Office JS returns for the same document (check 42's U+0002, a text box left out).
   - docx4j-python's CR-011 Q4 goes the other way: its `Body` and `Paragraph` text become the model,
     a departure from Office JS. The two ports should agree, and that is Jason's call for both.
   - The editor accepts D2 on one condition: the model's runs map back to `Paragraph.text`
     (section 4.4). The exemption's contract then says which text each field counts in.
3. **D3, `outline()` on the model.** Recommended. It is this package's own reader, not Office JS's,
   and the paper's section 10 names it with `getText` as what goes structural.
   - Its paragraph text becomes the model's: hidden text out, a deleted mark joined.
   - It lists text boxes after their anchor, and takes `TextOptions`.
   - Its shape stays: `paragraphs`, `tables`, `headers`, `footers`.
   - The editor's outline verb reads it, so this moves the editor's answers. That is what ED-008
     asks for.
4. **D4, the text-box address is `body/3/textbox:0/1`.** Recommended: keep the proposal unchanged.
   - docx4j implements it (`608e40023`), and python and the editor wait on it.
   - REQ-519's NOTE 2 gives the final spelling to this CR. Deciding it lets the specification mark
     the segment decided.
   - With it, `pkg.paragraphAt` resolves the `footnote:`, `endnote:` and `comment:` prefixes its
     bodies already use.
5. **D5, text-box views are read-only here.** Recommended.
   - A box exists once in each branch of its `mc:AlternateContent`: `wps:txbx` in the Choice and
     `v:textbox` in the Fallback.
   - CR-010's D2 has mutators edit every branch. That needs a mapping between the two boxes'
     paragraphs, which nothing has today.
   - So writes into a text box (`insertText`, `replaceText` inside one, bindings, paraIds) are a
     later CR. This CR's views throw `NotSupportedError` from every mutator.
6. **D6, U+0002 in the Office JS readers.** Check 42 measured that Office JS's `paragraph.text`
   reads each footnote and endnote reference as U+0002, where this package gives nothing.
   - Recommended: `Paragraph.text`, and the readers built on it, give U+0002 for each reference. In
     the model a reference is `[n]` (REQ-503).
   - The cost:
     - `Paragraph.text` moves off `textOf` to this package's own run reader, the case named when
       `textOf` was kept;
     - `Range` offsets and `search` count the character.
   - So a Word check comes first, check 48: whether Office JS's `search` matches across a reference,
     and what a `Range` over one reads.
7. **D7, the order and the first claim.** Recommended:
   - phases 0 to 3 make the three classes claimable, with section 5's statements declared and
     pending;
   - phase 5 fills them one at a time, each with Jason's go.
   - The alternative, claiming nothing until every statement passes, leaves the editor's ED-008
     waiting on a number-format port it doesn't need.
8. **D8, the oracle.** Recommended, all three of:
   - **(a) The conformance suite.** Copied into `test/fixtures/text-extraction/` at a recorded
     docx4j commit, with a provenance README (as `test/golden/`), and run by a Node mirror of
     `ExtractionConformance`.
   - **(b) The agreement test** (REQ-406 and REQ-1202) over the 128 CR-043 fixtures and the probes.
     These are copied too: 4.3 MB.
   - **(c) Block-model parity goldens.** A `TextHarness` in `test/java` records what docx4j's
     `Texts.of` answers per fixture: blocks, addresses, text per view, and a few option sets.
     They are compared as `parity.test.mjs` compares and held to zero differences.
     - These are docx4j's answers, as the paper's dependency rule requires ("the ports port the Java
       goldens").
     - They reach what the suite doesn't: REQ-519's addresses are pinned only by docx4j's own
       `TextsTest`.
     - (c) waits for docx4j to push `VERSION_17_3_4`, or release 17.3.4, so the weekly workflow can
       rebuild them. That needs CR-011 phase 0's move of the parity workflow and the pom.
     - They are cut at docx4j `8d32bf928` or later. Before it, every header or footer block's address
       began with the part content's Java `toString()` (`org.docx4j.wml.Ftr@50bb1c1ffooter:rId9/0`,
       a local variable in `Extractor.headerOrFooter` shadowing the prefix). It now reads
       `footer:rId9/0`, which `TextsTest.headersBySection` asserts and which this package's
       `HeaderPart` and `FooterPart` bodies already give. Section 2 was read at `3dcbb3764`, before
       the fix; nothing here was taken from those addresses (docx4j-25, by way of the portfolio,
       2026-10-19).
9. **D9, REQ-510 in the Emulator, first.** Recommended: port `Emulator.levelStyleId`.
   - A numbering level belongs to one paragraph style: the one its `w:lvl/w:pStyle` names, else the
     first paragraph style in `styles.xml` whose own `w:numPr` names it.
   - Any other style carrying the level gives no label and no count, but keeps the indent.
   - Word's labels from `LevelOwnerTest`'s three documents are the test.
   - It changes `Body.listLabels`, `ListItem.listString` and the parity goldens wherever two
     paragraph styles carry one unowned level. docx4j-25 says Word-saved documents never have that.
   - It is independent of the rest, and python's parity waits on it (its CR-011 risk 3). So it is
     phase 1. It is separable as its own CR if Jason prefers.

### 6.1 What the decisions settle, and what they leave (2026-10-21)

Jason took all nine on 2026-10-21: "CR-012 all decisions as recommended". Each stands as written
above. Read against what has moved since the CR was written:

- **D2 decides this package's readers, not python's.** docx4j-python's CR-011 Q4 makes its `Body`
  and `Paragraph` text the model. Until that is decided the same way, which is Jason's call there,
  the two ports' `paragraph.text` disagree for the same document (section 8's last risk).
  - The exemption is still to be asked. REQ-202, as WD 0.26 reads it, admits only a deprecated
    getter. It goes to the specification through the portfolio session (section 9).
  - **Asked and granted in WD 0.27** (portfolio `804007d`, 2026-10-21, Jason: "draft 27: good"). REQ-202
    now ends: "A reader whose contract is another API's that the implementation emulates (Office JS's
    `paragraph.text`) MAY likewise remain outside the layers if it is documented as that API's text
    and not the text model, and each of the text model's runs records where its text lies in that
    API's text, so that the two map onto each other." `TextRun.officeOffset` (section 4.4) meets the
    last condition, so it is phase 2's to ship with the blocks.
- **D4.** REQ-519's second NOTE in WD 0.26 still calls the text-box segment a proposal. The
  specification is asked to mark it decided.
  - **Decided in WD 0.27.** REQ-518 says "the form is `body/3/textbox:0/1`, REQ-519", and REQ-519's NOTE
    records the segment as adopted by this CR's D4 (Jason, 2026-10-21), as docx4j implements it.
- **D6 waits on check 48.** Check 48 isn't written yet. It is a Word check:
  - whether Office JS's `search` matches across a note reference, and what a `Range` over one reads;
  - whether every `w:br` reads as U+000B (section 12.3).

  It comes before phase 4 moves `Paragraph.text`. Until it is run, `Paragraph.text` is unchanged.
  - **Written 2026-10-21 and run the same day** (`test/README.md` check 48,
    `test/fixtures/check48/build.mjs`; Jason: "Write Word check 48"); section 6.2 has the answers. It measures every kind of inline content the run reader will map,
    not only the two above: note and comment references, the four breaks, tabs, hyphens, a symbol,
    hidden text, both revision kinds, both field forms, a hyperlink, a content control, a picture, an
    equation and a table. For each it reads `paragraph.text`, the paragraph's range, `body.text`,
    `search` across the item (with Word's `^` Find codes) and a range from one side to the other. This
    package's answers on the same file are recorded beside it.
- **D8 (c) no longer waits.** docx4j's `VERSION_17_3_4` is public: on GitHub at `5c691fc1f`
  (committed 2026-10-20) as of this writing. It holds `8d32bf928`'s address fix and `d9acdf5e2`'s
  level owner, and the parity workflow checks it out since CR-011 phase 0. So the block-model
  goldens can be cut from a branch commit with phase 2 rather than after it.
  - `test/java/pom.xml` resolves the 17.3.3 release for a hand-run, and that has no
    `org.docx4j.model.text`. So until 17.3.4 is released, a `TextHarness` runs against docx4j built
    from the commit it records, in a separate Maven repository.
- **D9 moves none of the 62 parity goldens.** docx4j at `5c691fc1f` already reads the unlinked
  level's owner in its labels (`Emulator.levelStyleId`, through `styleLinkedElsewhere`), and gave
  the same answers on all 214 goldens (CR-011 section 10.1). So it moves no label in those fixtures,
  and `LevelOwnerTest`'s three documents and Word's labels are the test, as D9 says.
- **The specification has moved on.** This CR read WD 0.16. The portfolio's copy is WD 0.26
  (2026-10-21). 0.17 to 0.26 are mostly:
  - the inspector, not in scope;
  - `altChunk` (REQ-513, phase 5e): an RTF chunk through an RTF reader, and `display: none` in an
    HTML, XHTML or MHT chunk as hidden text;
  - REQ-504 leaving out a comment with no anchor in the main document, a header or footer, or a
    note (0.20), which is phase 2's.

  Phase 0 starts by reading those changes, and the suite at the docx4j commit it copies. It did
  (section 13.1), and by then the specification was WD 0.27.
- **Still open, and not one of the nine:** whether the editor's `ms-docx-250.docx` may be committed
  here (section 4.4). Until Jason says so, phase 2 reads it from the editor's checkout. **Answered
  2026-10-21: no** (Jason, by way of the editor's session; section 4.4).

### 6.2 Check 48's answers, and what they ask of phase 4 (2026-10-21)

Jason ran check 48 in Word 365 (16.0.20326.20232, PC) on 2026-10-21. His JSON is
`test/fixtures/check48/48-text-word365.json`, and `test/README.md` check 48 has the whole table.
`paragraph.text` and a range over the same content agree in every case. Office JS's text is Word's own
character stream, and it differs from `Paragraph.text` here (through `textOf`) in most of the 18 cases:

| Content | Office JS | Here |
|---|---|---|
| Footnote or endnote reference | U+0002 | nothing |
| `w:br`, page break, column break, `w:cr` | U+000B, U+000C, U+000E, U+000D | `\n` each |
| `w:ptab` | `0` | nothing |
| Non-breaking, optional hyphen | U+001E, U+001F | U+2011, U+00AD |
| `w:sym`, any font or code (check 48b) | `(` | the code point (U+F04A) |
| Hidden run, its own `w:vanish` or its style's (check 48b) | left out | kept |
| Tracked deletion | in, in All Markup, check 48's view (out in Word's default, check 48b) | out |
| Equation `x=1` | ` 𝑥=1 `, Word's math italic | nothing |
| Between paragraphs (`body.text`), after a cell | `\r`; `\t` | `\n`; `\n` |

The comment reference, the tab, the insertion, both field forms, a hyperlink, a content control and a
picture agree: nothing for the reference and the picture, the text for the rest.

Office JS's `search` follows its own rules over that stream:
- a plain query matches across a comment reference and an optional hyphen, and `-` matches a
  non-breaking hyphen;
- it doesn't match across a note reference, a break, a tab, a symbol or a picture;
- Word's Find codes do (`^f`, `^e`, `^l`, `^m`, `^t`, `^~`, `^-`, `^g`);
- the picture is a position in a search (`^g`) but nothing in the text;
- it finds a hidden word, its hit's text `""`, and a deleted word.

So D6 was too narrow. U+0002 is one of eight characters, and hidden text goes the other way from this
package's. Check 48b (below) found that deleted text, and what `search` finds, depend on Word's view. Phase 4 needs Jason's answer to three questions first:

1. **How far `Paragraph.text` follows Office JS.** Recommended: all of it.
   - Every character as the table gives it: hidden text out, deleted text in, the equation as Word's
     math text. In `Body.text`, `\r` between paragraphs and `\t` after each cell.
   - D2's contract is Office JS's text, and an offset the editor counts in `Paragraph.text` is then
     the one Word counts.
   - A reader that wants clean text has the text model, from phase 2.
   - The alternative, Office JS's characters with this package's content rules (hidden kept, deleted
     out), is neither Office JS's text nor the model's.
2. **Which view.** Whether Office JS's text drops hidden text and keeps deleted text may depend on
   Word's view: whether hidden text is shown (File > Options > Display), and Review > Display for
   Review (Simple Markup, All Markup, No Markup, Original). The run didn't record it. This package has
   no view, so it needs one rule.
   - Recommended: a short follow-up, check 48b. The same file and snippet, run with hidden text shown
     and not, under each of the four markup displays.
   - Then take Word's default view: hidden text not shown, and Simple Markup, Word 365's default, as
     check 48b confirms.
3. **Search.** Recommended: phase 4's `search` takes Office JS's rules, Word's Find codes included,
   each matching its character in the table. A `^g` matches a picture's position, which takes no
   character in the text and so needs an offset map of its own.

**Jason's answers, 2026-10-21: questions 1 and 3 as recommended** ("q1 and q3: i agree"); question 2
below, after check 48b.
`Paragraph.text` follows Office JS in all of it, and phase 4's `search` takes Office JS's rules, Word's
Find codes included. Question 2, the view, waits on check 48b (`test/README.md`; written the same day,
with the editor's two refinements and a run hidden through its character style, five views in one run
of the snippet).

**Check 48b's answer to question 2** (run 2026-10-21; `test/README.md` check 48b). The five views were
measured on check 48's file. A second run in Word's defaults, on 48b's own file, took its cases 19 and
20: every `w:sym` reads `(`, whatever its font or code (the editor's question), and a run hidden through
its character style is left out as a run's own `w:vanish` is.
- **`paragraph.text` never holds hidden text**, shown or not.
- **It follows Review > Display for Review:**
  - Simple Markup, Word 365's default, and No Markup give the accepted text;
  - All Markup gives deleted and inserted text both;
  - Original gives the original text.
- **`search` matches what is displayed.** A hidden word is found only while hidden text is shown;
  otherwise a query matches across it. A deleted word is found in All Markup and Original.
- **`getReviewedText('Current')` and `getReviewedText('Original')` don't depend on the view.** They
  give Word's raw stream of the accepted or original text: hidden text kept, a field as U+0013 code
  U+0014 result U+0015, a hyperlink as its `HYPERLINK` field, a content control as `<...>`, a picture
  as `/`.

**Decided 2026-10-21 (Jason: "Word's default view: Simple Markup, with hidden text not shown"), as
recommended.** The rule is Word's default view, Simple Markup with hidden text not shown:
- `Paragraph.text` is the accepted text, leaving hidden text out, in check 48's characters.
- `search` matches over that: it neither finds a hidden word nor a deleted one, and matches across
  both.
- That is what an add-in reads in Word's default view. In content it is the accepted view that
  `getText({ view: 'accepted' })` reads, less hidden text; only the characters differ.
- `getReviewedText` is Office JS's own view-independent reader. It could be added to the content API
  later, as Word's stream with its field and object characters, but phase 4 doesn't need it.

The editor accepts the rule (2026-10-21, its ED-008 section 8.3, editor `d10f116`). Its find bar and its
agent's spans read the accepted view already, so only check 48's characters and hidden text move for it
at phase 4's install. Whether its find bar matches deleted text in All Markup, as Word's Find does, is
its own choice, stated as a departure from `body.search` if made.

**The editor's answers** (2026-10-21, its ED-008 section 8.3, editor `1505b8e`; for Jason):
1. Yes, all of it, as D2's contract. Its `atomText` moves with the install that carries it: the
   characters above, a `w:cr` told apart from a `w:br` at import (today both are one break there), the
   equation read through this package. Hidden text and deletions are not a character table; it pins
   them as known differences until it models `w:vanish` (effective, styles included) and question 3.
2. Check 48b, as recommended, and two refinements to it:
   - A second Wingdings symbol and a `Symbol`-font one. F04A reads as `(`, which is not its low byte
     (`J`), so one sample doesn't say whether Word maps each symbol or writes one constant character.
   - `getReviewedText('Current')` and `getReviewedText('Original')` per paragraph (Office JS, WordApi
     1.4). With them one run can say whether `text` is the displayed text or everything, without a
     run per markup display.
3. Yes. Its find bar holds to the engine's search, and finding a deleted word fits what it intends for
   ED-008 step 2: the find bar matches what its markup view shows, and the agent's find keeps counting
   in the accepted text (ED-008 section 3.1).

It also notes that a `w:cr` reads as U+000D, the character `body.text` puts between paragraphs, so in
`body.text` a `w:cr` can't be told from a paragraph's end.

**`officeOffset`** (section 4.4) counts in this stream: a `TextRun`'s offset in `Paragraph.text` steps
over each U+0002 and break character, and over hidden text where Office JS leaves it out, as the
portfolio session noted (REQ-202's emulated-API exemption asks only that the two map onto each other).

**What it costs.** In any paragraph holding one of these (a break, a note reference, a hyphen, a
symbol, hidden text, a tracked deletion, an equation), the editor's spans move. So its `paragraphText`
changes in the same install (section 4.4, the editor's fifth ask). Phase 4 grows by about a day: the
character table, the view rule, the search rules and the offset map. `TrackedChange.text`, `Table.values`
and the other readers of section 4.2's first row aren't measured here; they follow `Paragraph.text`
unless a check says otherwise.

## 7. Phases and sizes

| Phase | What | Size |
|---|---|---|
| 0 | The suite and the oracle (D8 a and b). Copy the fixtures, TSVs and goldens with provenance; the Node conformance runner with an engine that implements nothing (everything pending); the agreement test's runner; the understood-set assertion and the measurement of the 11 (7 since CR-010 section 15). **Done 2026-10-21, section 13** | 1 day |
| 1 | REQ-510's level ownership in the Emulator (D9), with `LevelOwnerTest`'s documents and Word's labels. **Done 2026-10-21, section 14** | ½ to 1 day |
| 2 | The plain-text model (sections 4.1 and 4.4): `Texts.of`, its part and content overloads with `TextContext`, and `ofResolved`; the source references; the three views and the agreement test passing; the stories, notes, comments, text boxes and addresses (D4); fields cached, codes and the TOC; hidden text; placeholders and bindings; images; properties; tables; the characters; CriticMarkup; the block model; the warnings, the read-time `mce.branches_differ` among them; `Texts.of` measured on `ms-docx-250.docx`. **Done 2026-10-21, section 15** (`paragraphAt`'s `footnote:`, `endnote:` and `comment:` with phase 4's views) | 7 to 9 days |
| 3 | Markdown (REQ-703, REQ-704): headings, emphasis, lists by the numbering model with REQ-703's interrupted-list rules, notes, GFM tables, front matter; `MarkdownExporter.blocks`. **Done 2026-10-21, section 16** | 2 to 3 days |
| 4 | The readers (D3, D5, D6): `outline()` on the model; text-box `Paragraph` views at their addresses; U+0002 after check 48; ED-009's run content in a kept branch, read and edited, check 49 run 2026-10-20 (section 12). **Done 2026-10-21, section 17** | 3½ to 4½ days |
| 5 | Section 5's statements, each its own go: a `fields: update`, b math as LaTeX, c charts (after CR-009) and SmartArt, d embedded, e altChunk | each 1 to 4 days |
| 6 | Block-model parity goldens (D8 c). docx4j's 17.3.4 work is now public, so this can go with phase 2 (section 6.1). **Done 2026-10-23, section 20**, from the 17.3.4 release | 1 day |

The estimates are rough. Phase 2 is the bulk, and it is where the agreement test will find the
deleted-mark and rejected-field cases the paper's REQ-406 NOTE records ("both ports' text views of
17 October fail it").

## 8. Risks

- **Labels move** (D9). Wherever a document has two paragraph styles on one unowned level,
  `listString` changes for every reader, Office JS's included. The three Word documents are the
  evidence that the new answer is Word's.
- **The suite is docx4j's.** Its scenarios encode docx4j's option handling, and its
  `textRequirements` makes exceptions for named cases. The Node runner mirrors them as written, and
  any difference goes back to docx4j rather than into the runner.
- **Embedded xlsx text needs Excel's number formats** (REQ-512). Nothing here formats numbers. A port
  of a formatter is the largest single item in phase 5, and it is why D7 doesn't wait for it.
- **Size.** The walk reads every story on each call. `Texts.of` is a whole-document read, and the
  editor calls it per verb. Phase 2 measures it on the editor's 255-page benchmark, and a read at an
  address takes the content overload (section 4.4). If the whole read is still too slow, a
  per-package cache invalidated by edits is a later measure, not part of this CR.
- **Two ports, one rule** (D2). If python's Q4 and this CR's D2 are decided differently, the two
  ports' `paragraph.text` disagree for the same document.

## 9. Not in scope, and hand-offs

- **The inspector** (section 9, REQ-901 to 904). docx4j plans it on its anonymiser's walker. It
  comes after that.
- **HTML export** (section 7.3). This package has no HTML exporter.
- **Strict conversion** (REQ-203). CR-001 section 17.6 left it out.
- **Writes into text boxes** (D5).
- **Text boxes in `search` and `replaceText`.** That needs a Word check of what Office JS's search
  does in a box, and D5's mapping for the replacement.
- **The editor** (ED-008) consumes the options, the blocks, the Markdown and the warnings. Its
  review is section 11. Its step 2 installs the release that carries phases 0 to 3.
- **docx4j-python** (CR-011) is to agree with D2 and D4.
- **The specification** is to settle the REQ-202 exemption (D2) and mark REQ-519's text-box segment
  decided (D4), through the portfolio session.

## 10. References

- docx4j CR-046, `docs/developer/change-requests/CR-046-text-extraction-behaviour-model.md`,
  `VERSION_17_3_4`, done 2026-10-18. Commits:
  - phase 0 `c0c72ecef` and `65a527d47`;
  - phase 1 `f71cdd299` and `8da15bb8c`;
  - phase 2 `608e40023` and `187e5a367` (with CR-047);
  - phase 3 `f59828e62`, with `d9acdf5e2` after it (the level owner and the goldens as the WD cites
    them);
  - suite changes `a41de133b` (several options in a row) and `3dcbb3764` (the third fixture, the
    capability rules).

  All unpushed when read.
- The package `org.docx4j.model.text`. The harness is
  `docx4j-core-tests/src/test/java/org/docx4j/textextraction/`: `ExtractionConformance`,
  `TextsAdapter`, `ExtractionConformanceTest`. Also
  `org/docx4j/model/text/ViewAgreementTest.java` and
  `org/docx4j/model/listnumbering/LevelOwnerTest.java`.
- The suite: `docx4j-core-tests/src/test/resources/text-extraction/` (`GOLDENS.md`, `phase0/`).
- The specification: portfolio `docs/text_extraction_specification_wd.md`, WD 0.16 (`dae90bf`,
  2026-10-19). The paper: `docs/text_extraction_behaviour_model.md` (section 10, section 10a
  item 4).
- docx4j-python CR-011, `docs/change-requests/CR-011-one-text-model.md`.
- This package:
  - CR-002 section 3.3 (addresses);
  - CR-010 sections 12 (D7, D8), 12.6 (check 42) and 14.7;
  - CR-001 section 17.6 (Strict);
  - CR-009 (the chart read model);
  - CR-011 (tracked changes in every story, which shares the story order);
  - `test/README.md` check 42.

## 11. The editor's review (2026-10-19)

The editor (`docx4j-ts-editor-50`) read the CR against what ED-008's `read`, `find` and `outline`
need. It accepted D3, and D1, D4, D5, D7 and D8 as recommended. It made five asks, all taken into
section 4.4:

1. **Two texts per paragraph under D2.** The editor's spans (`set_format`, `delete`, `comment`), its
   `if_text` and its change report count in `Paragraph.text`. Under D2 a block's text differs
   wherever hidden text, a note reference, a joined mark or a text box is involved. So a hit taken
   from the blocks would edit the wrong characters.
   - Asked: each block and run carries its source, and each run its offset in Office JS's text where
     it contributes. Taken as `source` and `officeOffset`.
   - Without that the editor would keep `find` on `Paragraph.text` and use the model for snippets
     only, two readers for one verb.
   - The REQ-202 exemption is fine with the editor on this condition.
2. **The call site isn't the package.** The editor's reading tools run inside `session.readTree`,
   which exports only the main story before the callback, so `Texts.of(pkg)` would read stale notes
   and headers and miss the session's comments.
   - Asked: docx4j's overloads over one part and over a content object, and a way to assemble
     several calls into one result with note numbers and list values right.
   - Taken as the overloads with `TextContext` and `TextResult.concat`.
3. **Markdown per block.** The editor puts an address comment before each block and caps the
   result, and one joined string doesn't allow that. Taken as `MarkdownExporter.blocks`.
4. **Cost per call.** The editor calls per verb, after each of the agent's edits, on documents up to
   its 255-page benchmark.
   - Asked: phase 2 measures on it, and a read at an address doesn't walk the whole document. Taken.
   - The editor hands the fixture over.
5. **D6 and check 48.** U+0002 in `Paragraph.text` moves every span in a paragraph with a reference
   by one character per reference. Asked: check 48's result, including whether Office JS's search
   matches across the character, before the change. Taken.

Smaller points, recorded:
- D3 doesn't move the editor's own outline tool by itself. That tool reads `Paragraph.text`, and
  ED-008 moves it onto the blocks. The in-app outline panel is unchanged.
- Under D4 and D5 the editor's `Address` and `addressOf` follow at the install. Its XPath find then
  stops at a box's paragraph rather than the anchor.
- D7 suits ED-008. Its step 2 installs the release carrying phases 0 to 3. Phase 4 isn't on its
  path, and phase 5 fills in behind.
- The warnings' block-grammar addresses are what `read` needs.
- The editor's pending insertions in a room are `w:ins` by the agent and read as accepted text. No
  special case is needed.

## 12. Run content in a kept branch (the editor's ED-009, 2026-10-20)

The editor's ED-009 (accepted by Jason on 2026-10-20, editor main `0a2ec4d`) covers Jason's probes,
`mc-simple.docx`, `mc-run.docx` and a paragraph with ten Choices. They put bare `w:t` in the branches
of a run-level `mc:AlternateContent`, and runs in those of a paragraph-level one. Word 365 shows the
first Choice it understands. The editor now projects the selected branch's items as the run's own,
editable. Its question 1 (ED-009 section 6, proposal P4) is for this CR. Jason, 2026-10-20: "do as the
editor asks re Q1, Q2". Question 2 is CR-010 section 15.

### 12.1 What this package reads and edits today

Measured on `f8617e8` over the editor's `mc-branches.docx`. It is built from `mc-simple.docx`,
case by case.

| Case | Shape | `Paragraph.text`, kept | resolved (`mcePreprocess: true`) |
|---|---|---|---|
| 1 | `w:r/mc:AlternateContent`, a `w:t` in each branch | `""` | `"The Earth is flat"` |
| 2 | the same, with a tab and a break in the Choice | `""` | `"Before\tafter the tab\nafter the break"` |
| 6 | ten Choices after a run `I prefer ` | `"I prefer "` | `"I prefer w14"` |
| 8 | `w:p/mc:AlternateContent`, runs in each branch | `"bold ying plain ying"` | `"bold ying plain ying"` |

- **Run-level** (cases 1, 2 and 6). The element is one object segment of no text (CR-010 section
  13.1), so `search('flat')` finds nothing in case 1. That is the difference the editor pins in its
  `alternate-content.test.mts`, naming ED-009.
- **Paragraph-level** (case 8). `Paragraph.text` and `search` go through the objects package's
  `textOf`, which reads the branch. The mutators go through `segmentsOf`, which doesn't list the
  element ("Word writes none, and the corpus has none", CR-010 section 13.1). So a `Range` that
  `search` returns inside the branch lies past every segment, and on a kept load:
  - `insertText('very ', 'Start')` writes a new run after the element, at the paragraph's end;
  - `insertText('PLAIN', 'Replace')` writes `PLAIN` there and leaves ` plain ying` in place, so
    the text reads `bold ying plain yingPLAIN`;
  - `delete()` and `font.italic = true` change nothing.

  None of them throws. This is a defect in 0.5.0, whose load keeps the element by default.
  Resolved, the element is gone and all four edit as they should.
- **Where the shape occurs.** Not in a Word-written file in the corpus. Over its 490 `.docx` files
  (this repository's fixtures and docx4j-core-tests' resources at `VERSION_17_3_4`), 13
  paragraph-level elements hold runs in their branches. All 13 are in docx4j's hand-built
  text-extraction probes (`extraction-probe.docx` and its four copies under `phase0/`), which phase 0
  copies here. CR-010 section 13.1's "the corpus has none" was measured before those probes. Jason's
  probe was built by hand too.
- **Through the editor's agent.** The companion's `find` returns spans from `Paragraph.search`, and
  its `edit` deletes or replaces through the engine's `Range`. So an agent that finds text in such a
  branch and edits it gets a success for an edit that went wrong or did nothing (the editor,
  2026-10-20; its `docs/developer/upstream-limitations.md` item 23).

### 12.2 The rule (the editor's, as asked)

1. **A run-level element** whose selected branch (`selectedBranchOf`) holds run items reads as
   those items. Its `w:t` are text segments at the run's offsets, its tabs and breaks their
   characters, and its objects objects.
2. **A paragraph-level element** reads as the runs its selected branch holds. That goes for
   `segmentsOf` too, so the text and the mutators agree.
3. **An edit** through the content API over such a paragraph lands in the selected branch. The
   other branches are kept as they were read. Since CR-040 D3 (a) (22 December 2026), a tracked
   deletion of a run-level element's text, and its rejection, rename `w:t` and `w:delText` in every
   branch, as Word's saves have an emoji's `Fallback` and docx4j's `d9ed3e000` writes.
4. **A deletion** that takes the whole element takes every branch with it, as now (CR-010 section
   13.1).
5. **CR-010's one-object rule stays** for the shape Word writes, a text box. A selected branch
   holding a `w:drawing` or a `w:pict` reads as one object, and D5's text-box views are unchanged.

### 12.3 What follows

- **Item 3 departs from CR-010's D2** (mutators edit every branch, decided 2026-10-17) for this
  shape. Nothing maps a Fallback's text to the Choice's, as D5 says of text boxes. So after an edit
  the branches disagree. That is what the editor's ED-009 writes, and the next load's
  `mce.branches_differ` reports it. Taken with the rule; Jason's to reverse.
  - **Office JS edits the same way.** Check 49: an `insertText` through a range over a branch's text
    lands where it says, and Word's save holds the edit.
  - **Word does the same, and more.** Jason's Word 365 save of the editor's check file (ED-009
    section 9.2, 2026-10-20) has no `mc:AlternateContent` left. Every element, edited or not,
    run-level or paragraph-level, became its selected branch's items as plain runs, and every Fallback
    was dropped. So a stale branch matters only to a reader that doesn't understand the Choice, until
    Word next saves the file. docx4j CR-021 section 8.1's "Word keeps a paragraph-level element under
    `w:p`" holds for a bare drawing, the case it measured; with runs in the Choice, Word resolves it.
- **D2, the Office JS readers.** Items 1 and 2 change `Paragraph.text`, `search`, `Range` offsets
  and `replaceText` for these shapes. Under D2 those keep Office JS's text, and what Office JS's
  `paragraph.text` reads for a branch's text isn't measured. Word displays the selected Choice;
  that's the probe. So **check 49** came first. It read `paragraph.text`, `search` and a range over a
  branch's text in Word 365 (`test/README.md`). If Office JS read the branch, the rule would be Office
  JS's and D2 would hold; if not, the question would go back to Jason.
  - **Run 2026-10-20 (Jason, Script Lab, over the editor's `mc-branches.docx`): Office JS reads the
    branch.** `paragraph.text` gives the selected branch's words in all eight cases, run-level and
    paragraph-level, and never a Fallback's. `search` finds a word only a Choice holds, and never one
    only a Fallback holds. So items 1 and 2 are Office JS's text, and D2 holds.
  - **Found with it.** Office JS gives a `w:br` in a branch as U+000B, where `textOf` gives `\n`.
    Check 48 can measure whether that holds for every break, before `Paragraph.text` moves off
    `textOf` (D6).
- **`textOf`.** `Paragraph.text` calls it (D2), and it reads a paragraph-level branch but not a
  run-level one. Its branch choice is its own prefix set (section 1), and its output is kept stable
  (objects `c31cb83`). So item 1 is the same move as D6: `Paragraph.text` onto this package's run
  reader, which then takes `selectedBranchOf`'s branch. Phase 4 does both together.
- **The model** takes the selected branch wherever the element is (section 4.1, item 1). So the
  blocks read these shapes whatever the Office JS readers do, and the agreement test (D8 b) covers
  the probes.
- **The defect in 12.1.** Item 2 closes it. If it shouldn't wait for phase 4, there are two smaller
  fixes. One is `segmentsOf` listing a paragraph-level element's selected runs, items 2 and 3 for
  that shape alone (about half a day). The other is a mutator throwing `NotSupportedError` for a
  range its segments can't place. The editor would take the error first: its companion maps an
  engine error to a refusal with a reason, where today a silent no-op reports success. Jason's call.
- **Size.** Phase 4 grows by 1½ to 2½ days: the run reader under item 1 (shared with D6), items
  2 and 3, and the tests over the editor's eight cases.

### 12.4 Until then: an edit the runs can't place throws (implemented 2026-10-20)

*Superseded 2026-10-21 by phase 4 (section 17.3): the segments read the branch, so every offset is a place
in the runs, and these edits land in the selected branch.*

Jason, 2026-10-20, asked whether to fix the defect now: "yes to all 3 questions". Of section 12.3's
two smaller fixes, this is the error, the one the editor asked for first. Making the branch editable
now would take items 2 to 4 with it: a deletion emptying the branch, tracked changes inside it, the
run listings. Those are phase 4.

- **The rule.** `Paragraph.splitAt`, `splice` and `insertItemsAt` compare `Paragraph.text` with the
  segments' text. Where the two differ, they refuse an offset past the first difference, and an
  insertion at it, with `NotSupportedError` (`Word.ErrorCodes.notImplemented`), naming CR-012
  section 12. Every text edit goes through one of the three: `insertText`, `delete`, `replaceText`,
  `Range.font` writes, `insertOoxml`, content controls, hyperlinks and comments. Each refuses before
  it changes anything. A tracked `insertInlinePictureFromBase64(..., 'Replace')` checks before it adds
  its image part, which it otherwise does before its `splice`. A break or a picture at the paragraph's
  `Start` or `End` goes to the ends of its content, so it is placed right and not refused.
- **What still works.** An edit before the element. `Paragraph.text = value` with change tracking
  off, which replaces the whole content, every branch with it, as item 4 says. Every edit in a
  resolved load.
- **Where it applies.** Over the corpus's 14,236 body paragraphs (486 of its 490 `.docx` files load),
  `Paragraph.text` and the segments differ in 9. All 9 are in docx4j's text-extraction probes, and
  all are this shape. So no edit in a Word-written file is newly refused.
- **One consequence.** `Body.replaceText` works paragraph by paragraph, so a refusal in a later
  paragraph leaves the earlier paragraphs' replacements made.
- **Measured.** On the editor's case 8, kept: replace, insert at a range's start, delete, italic and
  `insertText('!', 'End')` each throw. Resolved, each edits as it says. `acceptAllRevisions` and
  `rejectAllRevisions` give the same trees and counts as before on the 488 files of CR-002 section 53.
- **Tests.** `kept-branches.test.mjs`: seven edits past the element each throw and leave the part
  unchanged, and so do a tracked replace and a tracked picture Replace, which adds no part. Edits
  before it work and keep every branch, the same seven edit the resolved paragraph exactly, and an
  edit beside a run-level element works. With the picture's check after `addImage`, the test fails
  ("no part added"). Against `8d90308` it fails ("Missing
  expected exception: replace"). The suite passes (878) and so does typecheck.

## 13. Phase 0: the suite and the oracle (implemented 2026-10-21)

Jason, 2026-10-21: "do CR-012 phases 0 and 1".

### 13.1 The specification since WD 0.16

Read from WD 0.17 to WD 0.27 (portfolio `804007d`, committed the same day, carrying this CR's two asks).
For this package:
- **0.17 to 0.22, the inspector** (section 9, REQ-901 to 907, REQ-1204). Not in scope (section 5).
  Its rows in the suite pend as "the inspector (CR-050)".
- **0.20, REQ-504.** A comment with no anchor in the main document, a header or footer, or a note is
  left out, as Word drops it on save. Phase 2's.
- **0.23 to 0.27, `altChunk` (REQ-513).** An RTF chunk is read through an RTF reader where there is
  one, and left out with `altchunk.not_expanded` where there isn't. An HTML, XHTML or MHT chunk is
  read through an HTML reader (a parser of [HTML]'s algorithm and a reader of its tree), and is not
  expanded where there is none. What `display: none` hides in one is hidden text. A chunk of more
  than 50,000 elements is not expanded. The suite's capability is now `html reader present` or
  `absent`, in place of 0.16's XHTML importer.
  - This package has neither reader. So its adapter advertises `html reader absent`, the
    capability the goldens are cut under, and case 36's and case 63's HTML rows, which need a
    reader, stay pending.
  - All of it is phase 5e's. Nothing in 0.17 to 0.27 changes phases 2 to 4 beyond REQ-504's rule.
- **0.27, this CR's asks.** REQ-202's exemption and REQ-518/519's text-box segment, section 6.1.

### 13.2 The copy

`test/text-extraction/` (its `README.md` is the provenance):
- `suite/` is docx4j's `docx4j-core-tests/src/test/resources/text-extraction/`, all 80 files,
  unedited.
- `revisions/` holds the 9 of docx4j's 128 CR-043 fixtures that `test/fixtures/` didn't already
  have. The other 119 were there byte for byte, from this package's own checks and CR-011.
- `understood-namespaces.txt` is docx4j's published list.
- `manifest.json` gives every file's docx4j path, SHA-1 and path here.

That is 1.7 MB in all, where section 6 estimated 4.3 MB. `scripts/copy-text-extraction-suite.mjs
<docx4j> <commit>` makes the copy from the commit with `git archive`, never from a working tree.

**The commit is `198d015a3`** (`VERSION_17_3_4`, docx4j CR-053 under WD 0.28, Word's rounds 11 and 12),
committed 2026-10-21 and not yet pushed. Its suite is WD 0.28's (portfolio `f2046e5`, whose `[PROBE]`
cites `4a8833eea`) with only `support/inspect_oracle.py` changed: the oracle's decoder drops its
UTF-16 step, and no table, fixture, golden or document moves. The next WD revision cites it.
- The commit before it, `d18693760` (docx4j CR-043 section 15: a comment whose range a resolution
  empties goes whole, wherever its markers were, as Word 365 does), adds four fixtures under
  `revisions/`: `python/artefact8/` (three) and `editor/review/review-for-word-word365-rejected.docx`.
  They are copied too, which makes 13 of docx4j's 132 copied here and 119 found under
  `test/fixtures/`.
- The first copy, committed as `77c5e1e`, was at `1d108c0af` (CR-053 phase 2), the newest committed
  suite WD 0.27 cited. That suite differed from the pushed `5c691fc1f`, which is WD 0.26's
  `86449c013` unchanged, in three ways: case 36's and case 63's HTML rows need an HTML reader;
  their warning rows follow; and three goldens are recut without the chunk's text.
- `4a8833eea` adds a fifth fixture, `extraction-probe-html.docx`: four chunks for an inspector with
  an HTML reader, its findings in `expected-inspection-html.tsv` and its status in
  `expected-inspection-html-status.tsv`. The other four fixtures' inspection status now skips their
  HTML and MHT chunks as `not_decoded`, the oracle script (`inspect_oracle.py`) does the same, and
  the token rows' notes cite WD 0.27. No token row, golden or case statement moved.
- Jason, 2026-10-21: "wait for the WD 0.28 commit", then "WD 0.28 should be committed - ask the
  portfolio agent". The portfolio session's answer: copy at `4a8833eea`, since WD 0.28 cites it and
  every table and fixture is final there, and again at Word's round 11 commit, which would change only
  the oracle's decoder. Both were done the same day. At `198d015a3` the manifest showed exactly that
  one file changed in the suite, as the portfolio and docx4j-25 said.

**One departure from D8 (a)'s wording.** The copy is at `test/text-extraction/`, not
`test/fixtures/text-extraction/`. The weekly parity workflow's `RevisionsHarness` writes a golden
for every `.docx` with revision markup at any depth under `test/fixtures/`, and the probes hold
such markup. Under `test/fixtures/` they would have become CR-011 goldens, the 90 would have
moved, and differences there are CR-011's to investigate, not this phase's.

### 13.3 The runners

**`test/text-extraction/conformance.mjs`** is docx4j's `ExtractionConformance` as it stands at
`4a8833eea`, mirrored as written:
- the tables and their column check;
- REQ-1201's normalisation and counting, with the longer-marker rule;
- the markings;
- the requirements, with docx4j's named exceptions (case 21, case 25, `CHT34_AXIS_TITLE`), the
  scenario statements and the HTML reader's capability;
- the phases;
- the supplemental scenarios;
- the findings, order, inspection, counts and golden checks;
- since `4a8833eea`, the HTML reader's inspection of the fifth fixture, which compares `parsed` as well,
  leaves out a row that waits for a ruling (its `pending`) and reports it pending for that reason;
  and the other fixtures' whole inspection, which needs `html reader absent` as well.

An engine is the adapter `TextsAdapter` is in docx4j. Here it may be asynchronous, since `Texts.of`
will be. There is none until phase 2.

With no engine the suite has **1,584 rows, all pending**. By the phases of docx4j's CR-046, which
the report names: 618 are its phase 1 (the plain-text model), 697 its phase 2, 54 its phase 3
(Markdown) and 215 the inspector's. Here the first two are phase 2's, with phase 5's statements
among them, and the third is phase 3's.

The port was checked against docx4j's own run (its
`docx4j-core-tests/target/text-extraction/conformance.tsv`, written at 08:00 on 2026-10-21 after
`4a8833eea`: 1,584 rows, 1,565 passing and 19 pending; `198d015a3` moves no table, so no row):
- The 1,584 rows here are exactly docx4j's rows, in the same order.
- Each of docx4j's 19 pending rows pends here for the same phase, the fifth fixture's inspection
  among them (docx4j's run has no HTML reader).
- The first copy was checked the same way against docx4j's run of that morning: its 1,583 rows were
  docx4j's less the fifth fixture's 7.

The runner's own tests (`text-extraction.test.mjs`) port `ExtractionConformanceTest`'s checks of the
protocol: normalisation, marking, the golden reader, Markdown image destinations, an engine's rows
and a golden checked and a broken one failing, the order rows, the inspection compared by
occurrence, and the case statements against Appendix A and the README. One test is this package's
own: the HTML reader's inspection, whose `parsed` and `pending` docx4j's tests reach only through
its engine.

Not ported: the three tests of docx4j's builder output (`corpusHasEveryCaseAndValidPayloads`,
`inspectionOracleMatchesTheFixtures`, `docxAltChunkRequiresItsImportContentType`). They check the
fixtures docx4j builds. Here the manifest's hashes hold the copy to docx4j's files.

One Java detail is spelled out. Normalisation strips Java's `\s`, which is the six ASCII white-space
characters, and `\p{Z}`. JavaScript's `\s` adds U+FEFF, the only character it holds outside those,
so the runner names the characters. A test pins U+FEFF as kept.

**`test/text-extraction/agreement.mjs`** is docx4j's `ViewAgreementTest`. It covers 147 fixtures:
docx4j's 132 under `revisions/` and the 15 `.docx` under `text-extraction/`, in docx4j's order.
Each gets four comparisons (accepted and original, in the default scope and with every story
included), so 588 in all, every one pending.
- The copy route, the reference, runs now: `acceptAllRevisions` and `rejectAllRevisions` on each
  of the 147 complete without an exception, in about 4.5 seconds.
- docx4j's `d18693760` changes what `rejectAll` leaves of a comment on rejected inserted text, where
  this package still follows Word 2010 and 15 (CR-002 section 38). That changes the reference's
  comments, which the agreement test reads only with every story included. It is not this CR's to
  port: it belongs with CR-011's resolve-all verbs, and it waits on Jason. *Ported 2026-10-21 as
  CR-002 section 54, with `a8bc6cda9`'s range across paragraphs. The views (`ResolvedView`) make the
  same comments candidates; that half comes with this CR's views.*
- As docx4j does, the copy is the fixture loaded a second time, not `clone()`. docx4j's reason, a
  save dropping an unconventional `Requires` prefix (probe case 6), no longer holds here since
  objects 0.4.3 (CR-010 section 14.9). But a second load is the cheaper copy, so section 4.1's
  `Texts.ofResolved` may take a loaded package rather than clone one; phase 2 decides.

### 13.4 The understood set (REQ-306)

A test asserts this package's sets against docx4j's list:
- `UNDERSTOOD_NAMESPACES` is the list's first 107 URIs, in order;
- `READ_ONLY_UNDERSTOOD_NAMESPACES` is lines 109 to 112;
- the 7 others are named: line 108, `drawing/2016/11/diagram`, and lines 113 to 118, six SpreadsheetML
  revision namespaces.

**The measurement.** The corpus was:
- this repository's `test/`;
- the docx4j checkout, every module;
- the editor's checkout;
- the Enterprise chartex Office files, read in place;
- `~/vbShares`.

It held 14,531 Office files, of which 10,838 distinct packages read (217 didn't), with 189,750 XML
parts and 11,415 `mc:Choice` elements. **No `Requires` names a prefix bound to any of the 7.** They
are declared often, as `mc:Ignorable` namespaces on part roots: the diagram namespace in 30,215
parts, each revision namespace in 2,990 to 5,128. None is ever a Choice's requirement. So the
readers' set stays at 111, and the 7 are the documented difference. The scan is
`requires-scan.mjs` in the session's scratchpad. It was not committed, being a one-off over
machine-local corpora.

### 13.5 Tests

`text-extraction.test.mjs` has 15 tests:
- the copy against the manifest, with no file added;
- the case statements;
- eight protocol tests;
- the suite with no engine;
- the agreement fixtures, the copy route and the runner's report of a difference;
- the understood set.

The whole suite passes (999, with section 14's seven), and so does typecheck.

### 13.6 What phase 0 leaves

- **Copy again** whenever WD's `[PROBE]` moves. Recount the pending rows and port any runner
  change each time, as the README says.
- **D8 (c)**, the block-model goldens, goes with phase 2 or 6 (section 6.1).
- **Phase 2** installs the engine in `text-extraction.test.mjs` (`ENGINE`) and the agreement test's.

### 13.7 docx4j CR-053's hand-off, for phase 5e (2026-10-21)

docx4j-25 handed off docx4j CR-053 (phase 4) on 2026-10-21. docx4j is the oracle under WD 0.28, at
`35e304770`, `1d108c0af`, `4a8833eea` and `198d015a3`, which the suite copy carries. Nothing changes
here now:
- this package has no extractor;
- it writes no altChunk: its `html` module converts XHTML into WordprocessingML;
- `AlternativeFormatInputPart` is typed on load by its relationship, keeping the part's declared
  content type.

For phase 5e, and for any future writer of HTML chunks:
- **Writing** (docx4j `AltChunkHtml`):
  - strip a leading XML declaration, after a BOM and white space too, since Word 365 refuses one;
  - keep the declared encoding: UTF-8 with a BOM, or another encoding transcoded to UTF-8 with a BOM
    and its `meta` rewritten;
  - type a loaded chunk by its declared content type, the extension being the fallback (CR-053 D6).
- **Reading** (REQ-513):
  - An HTML, XHTML or MHT chunk is read only through an HTML reader: an [HTML]-algorithm parser and
    a reader of its tree. XHTML is read as HTML, well-formed or not. Without a reader the chunk is not
    expanded, with `altchunk.not_expanded` naming its content type.
  - Decoding (WD 0.28): a BOM; else a `meta` `charset` or `http-equiv`, by [ENCODING]'s labels
    (ISO-8859-1 and US-ASCII are windows-1252); else UTF-8 where valid; else windows-1252. There is no
    XML-declaration step and no UTF-16 detection without a BOM.
  - The hiding rule is WD 0.28 REQ-513's subset of CSS, with docx4j's `HtmlChunks` as the reference:
    - a selector list loses its whole rule on any selector Word ignores;
    - a rule inside any at-rule does not count;
    - a class matches only a host style of exactly its name;
    - elements Word doesn't know are transparent;
    - an explicit `display` other than `none` or `inherit` shows its content;
    - a table's row groups are read in source order.
  - A chunk over 50,000 parsed elements is not expanded.
- **Inspecting** (REQ-901, 902, 907; section 5 does not claim the inspector):
  - Without a reader, a chunk is skipped as `not_decoded`, its scripts and references still found.
  - With one, the inspector runs the extraction's import after REQ-907's limits. It gives one
    `text.hidden` per outermost hidden element holding text that isn't all white space, at its path
    in the parsed tree, and `parsed: html` on the `altchunk` finding.
  - Over 50,000 elements the inspector reports `limit.elements`.
- **The harness:** `htmlInspections` and `pend`, ported in section 13.3.

## 14. Phase 1: REQ-510, the level's owner (implemented 2026-10-21)

docx4j `d9acdf5e2` (CR-046 phase 3's follow-ups), ported:
- **`Emulator.levelStyleId(numId, ilvl)`**, and the static `Emulator.levelStyleId(numberingPart,
  numId, ilvl)` as docx4j has it. A level's owner is the paragraph style its `w:lvl/w:pStyle`
  names. Failing that, it is the first paragraph style in styles.xml whose own `w:numPr` names a
  `w:num` on the same `w:abstractNum` at that level (its `w:ilvl`, else 0). Otherwise there is none.
- **`styleLinkedElsewhere`** asks it in place of `getLinkedStyleId`. A paragraph naming no style is
  the default paragraph style's in the check.
- **`PropertyResolver.getStylesInOrder()`** is new: the styles part's `w:style` elements in document
  order, from the tree the resolver reads (its private copy, or the part's own once that is
  unmarshalled). docx4j reads the styles part's JAXB element there. The resolver held the order
  only in its id map until now.
- **`getNumber` with no `w:pPr`** resolves as an empty `w:pPr` does, against the default paragraph
  style (docx4j's change in the same commit). `peek` follows.
- **`NumberingResult.count`** was already docx4j's new `getValue()`. Its comment says so now.

**One docx4j inconsistency, found by the port and fixed in docx4j.** At `d9acdf5e2`, docx4j's
`numRefFor(pkg, null)` still answered "no pPr", not numbered. Its own comment calls it "the answer
getNumber acts on", and `getNumber` now numbered that paragraph. So in a document whose default
paragraph style is numbered, a paragraph with no `w:pPr` would have had a label from
`Body.listLabels` and `ListItem.listString`, while `Paragraph.isListItem` (through `numRefFor`) said
false.
- The parity harness records `numRefFor` per paragraph, so the first port (`77c5e1e`) kept docx4j's
  answer and pinned it in a test.
- Reported to docx4j the same day. Jason: "make the one-line fix so it matches getNumber" (docx4j
  `c283dffdb`, pinned by its `ParityAccessorsTest`: numId 1, ilvl 0, from the style).
- Ported. `numRefFor` resolves a missing `w:pPr` as an empty one, against the default paragraph style.
  As in docx4j, a package with no numbering part now answers "no numbering part" before anything
  else. Two tests changed with it: the pinned one now asserts numId 1, ilvl 0, not direct; and an
  older one that held "no pPr" now holds "no numbering part" and the default style's reason.
- The 62 parity goldens give 0 differences with it, so none of their fixtures has the case, and none
  is regenerated.

**Tests** (`numbering.test.mjs`) port the Emulator half of docx4j's `LevelOwnerTest`, with its three
documents in `test/fixtures/listnumbering/`:
- the three documents' labels, which are Word's, read off its PDFs;
- the same labels through `Body.listLabels`;
- the owners;
- the style that lost the level keeps its indent (720 and 720) and has no label;
- in `DefaultStyleNumberedTest`'s document, a paragraph with no `w:pPr` is numbered, and `numRefFor`
  agrees.

Against the code before the change all seven fail, the linked document's because its list C names
no style. With it, all seven pass.

Where the fixtures live: the parity `Harness` reads only `test/fixtures/` and its `parity/`, and the
three hold no revision markup, so neither weekly harness reads them.

**Parity.** The 62 goldens give 0 differences, as section 6.1 expected: their fixtures have no
style that loses a level. The text model's half of `LevelOwnerTest` (`theTextModelNumbersAsWordDoes`,
`theTextModelsCountIsTheLabels`) is phase 2's, with `TextNumbering`.

**Who sees it.** `Body.listLabels`, `ListItem.listString` and every other caller of
`Emulator.getNumber`, in a document where two paragraph styles carry one level that names no style.
The second style's paragraphs lose their label and their count, as in Word.

## 15. Phase 2: the plain-text model (implemented 2026-10-21)

Jason, 2026-10-21: "start CR-012 phase 2". The same day, on the result: "decisions accepted". So REQ-303 and
REQ-1203 stay unclaimed as section 15.3 says, and the departures of sections 15.5 and 15.6 stand. REQ-303 by
namespace URI is not asked of the objects package. REQ-307's wording went to the specification through the
portfolio session, and phase 6 follows separately. On REQ-307 Jason then chose docx4j's rule (section 15.6,
item 2).

### 15.1 What was built

- **`src/model/text/`**, exported from `./model` and `.`, docx4j's `org.docx4j.model.text` at `198d015a3` (it hasn't
  changed since; `VERSION_17_3_4` is at `4b9c71288`):
  - `Texts`: `of` for a package, for one story part, for content in a package and for content with no package;
    `ofResolved`, the copy route; `plainText`; `contextOf`; `normalize`.
  - `TextContext` and `PackageTrees` (section 15.4).
  - `TextOptions`, keyed by the specification's names (D1), with `TextOptionError` naming the statement of a
    refusal, and `TEXT_OPTION_NAMES`.
  - `TextResult` (with `concat`), `TextBlock`, `TextRun`, `TextRow`, `TextCell`, `TextField`, `TextNumbering`,
    `TextRevision`, `TextWarning`, `TextComment`, `TextImage`, `ImageDescription`, `ImageDescriber` and
    `AltTextDescriber`. docx4j's enum values are kept as strings (`'PARAGRAPH'`, `'TEXT_BOX'`,
    `'NOTE_REFERENCE'`), as CR-011 kept its change kinds, so a block model passed as JSON reads the same from
    either implementation.
  - The walk, `Extractor`, and the serialiser, `PlainText`: the listed, TSV and grid table forms,
    CriticMarkup with `markup_detail`, the brackets of REQ-707, the metadata block and `layout: indent`.
- **`src/model/content/ResolvedView.mts`**: docx4j's `org.docx4j.model.revisions.ResolvedView` (at `a8bc6cda9`, with
  U23's comment ranges across paragraphs), over this package's own listing (`trackedChangesOfStory`) and
  resolution. The moves are replayed on `TrackedChange.mts`'s `movePiecesOf`, which it now exports with
  `storyOf` and `MovePiece`. This is the half of docx4j `a8bc6cda9` that CR-002 section 54 left to the views: a
  comment a resolution would take whole goes from the `accepted` and `original` views too.

### 15.2 The package is never changed (REQ-204)

- Every tree a reading walks is read before the walk starts (`PackageTrees.read`): the main document, every
  note, comment, header and footer, the settings, the document properties, and the glossary when it is
  included. Each comes from `readContents()`: the live tree where its part is unmarshalled, a private parse
  where it isn't. The resolver and the numbering definitions were already read privately.
- The plan is made over those same trees, by identity, so content given to `Texts.of(pkg, content)` must be
  the package's own tree: its part unmarshalled. A private parse is a new tree each time.
- A binding's store is the custom XML part's DOM (`parseDocument`, which doesn't adopt it), or the core or
  application properties' XML parsed apart from the part.
- Tested: after a reading in every view with every option phase 2 takes, the three probes save byte for
  byte as before, and no part is unmarshalled. A package with no styles part isn't given one.

### 15.3 What the suite and the agreement test say

**The agreement test (REQ-406, REQ-1202): 588 comparisons, no difference.** Over its 147 fixtures, the views'
walk equals the copy that `acceptAllRevisions` or `rejectAllRevisions` leaves, read with no view logic, in
both views, in the default scope and with everything included. 94 of the 147 read differently in the two
views and 85 have a different number of lines, so the comparison is not empty.

**The suite: 735 rows pass and 849 pend.** The engine is `test/text-extraction/adapter.mjs` (docx4j's
`TextsAdapter`). It claims REQ-201 to 202, 204, 301 to 302, 304 to 307, 401 to 406, 501 to 505, 507 to 510, 514
to 518, 520, 601 to 603, 605 to 606, 701 to 702, 706 to 709, 801 to 802, 1001 and 1202, with "html reader
absent". What pends, by what it waits for:

| Waits for | Rows |
|---|---|
| The inspector: REQ-901 to 907 (186), with REQ-1204 (5), REQ-903 alone (24) | 215 |
| REQ-512, embedded (phase 5d) | 165 |
| REQ-506, `fields: update` (5a) | 153 |
| REQ-513, altChunk (5e) | 81 |
| REQ-512 and REQ-513 | 61 |
| REQ-511, charts and SmartArt (5c) | 54 |
| REQ-703, Markdown (phase 3) | 51 |
| REQ-513 with an HTML reader present | 15 |
| REQ-604, LaTeX (5b) | 12 |
| REQ-506 and REQ-512 | 12 |
| REQ-303, `Requires` by namespace URI (case 6) | 9 |
| REQ-1203, the whole-document goldens | 9 |
| REQ-511 and CR-047 (a chart's description) | 6 |
| REQ-512, REQ-513 and an HTML reader | 3 |
| REQ-703 and REQ-1203 | 3 |

- **REQ-1203.** The goldens hold the whole document, phase 5's content with it, so the statement is claimed
  when phase 5 is done. Until then a test of this package's own holds them as they can be held. The
  external and structure probes' six goldens are exact in every view, with the trailing line ends trimmed to
  one, as docx4j's `ExtractionGoldens` writes them. The main probe's three differ only on case 6's line and
  phase 5's lines: the equation not as LaTeX (case 32), the chart (34), the SmartArt (35) and the chunks (43
  to 47).
- **REQ-303.** Case 6 binds the `wps` namespace to the prefix `shape2010` and expects the URI to decide. This
  package matches `Requires` by prefix (`selectedBranchOf`, CR-010), which REQ-303 allows where the object
  model keeps no declarations, if documented. So case 6 reads the Fallback, and its rows pend. The objects
  package now keeps each `mc:Choice`'s source-only bindings (its CR-011, objects 0.4.3, for the marshal), but
  privately. Matching by URI would need a reader for them there, and `selectedBranchOf` taking it, so that the
  content API reads the same branch. That would be an objects CR, and is Jason's call; nothing else in the
  corpus rebinds a prefix (section 13.4).

### 15.4 The context and the overloads (section 4.4)

- **`TextContext`** is what a story needs from the rest of the document: the note references' order (`[n]`),
  the numbering states per story, the bookmarks (for phase 5a), the page markers so far, and each view's plan,
  made once. It is made by `Texts.contextOf(pkg)`, which reads every story once (`PackageTrees`). A call
  given one uses it and adds to it, and a call without one makes its own.
  - A context is one reading in one view. Its note numbers and list counts are that view's, so a call in
    another view is refused (`TextOptionError`), and so is a call over another package.
  - It is a snapshot: after the package changes, make another.
- **The part overload** reads the main document part (its story and text boxes; the notes it references are
  numbered in the context, not read), a header or a footer (addressed `header:rId3/...`), the footnotes or
  endnotes part, or the comments part. docx4j's takes the first three; the notes and comments parts are this
  package's, as the editor asked.
  - A notes part read under a context that hasn't read the main story reads it first, for the references'
    order alone, so a notes part read on its own numbers its notes as the package does.
  - Read in REQ-501's order under one context, the parts give the package's text: a test holds the
    concatenation equal to `Texts.of(pkg)` in all three views.
- **The content overload** reads in the package's view, addressed from `content`. It finds the part whose
  tree holds the content, for a hyperlink's relationship and a picture's image part, where docx4j passes
  none. With a context whose plan is made, one paragraph of the 255-page benchmark reads in under a
  millisecond.
- **`TextResult.concat`** joins results in the order given: the blocks one after another, the comments
  together, each warning once, the first's metadata and options.

### 15.5 Source references and `officeOffset` (section 4.4, REQ-202)

- A block's `source` is its paragraph's `w:p` (a joined block's first), a table's `w:tbl`, or a bound control's
  `w:sdt`. A run's `source` is its `w:r` and `w:p`.
- A run's `officeOffset` is where its text starts in its paragraph's `Paragraph.text`. That is the objects
  package's `textOf` today (D2), so the offset is computed by `textOf`'s own walk: its containers, its branch
  choice (the conventional prefixes) and its characters. Phase 4 moves `Paragraph.text` to check 48's
  characters, and this computation moves with it.
- **Within a run the two texts agree character for character.** A run that would join another across text
  `Paragraph.text` holds and the model leaves out stays apart. Examples are hidden text, a table of contents'
  result under `toc: false`, or a `w:ptab` (a tab here, nothing in `textOf`). docx4j joins such runs. The
  text is the same either way: only the block model's run boundaries differ, and only there.
- What only the model writes has no offset: a note reference or mark, a list label, a page marker, a field
  code, an image, a bound value. Text `Paragraph.text` holds and the model leaves out, such as hidden text,
  is the gap between two runs' offsets.
- These are not in the block model's JSON (`toJSON`), which holds no tree object (REQ-706).

### 15.6 Departures from docx4j, and what phase 2 leaves out

1. **`TextModelView`**, not `TextView` (D1's exception). The content API has exported a `TextView` since CR-002
   phase F: `getText`'s two views, `accepted` and `original`.
2. **`mce.branches_differ` reads each branch as docx4j does**: every `w:t`, `m:t` and `a:t` in it, whatever the
   view, hidden text included. The first implementation read each branch by the walk's rules, as section 4.1
   said and the paper's section 4.1 item 6 has it: revisions by the view, hidden runs left out unless
   `hidden: true`.
   - Over the 284 `.docx` files of `test/` (this repository's fixtures and the suite), in all three views,
     the two rules gave the same warnings, and no suite row moved either way.
   - REQ-307 didn't say which. The portfolio session put it to Jason for WD 0.29 and recommended docx4j's
     rule. A comparison REQ-307 lets an implementation make at load can't depend on a view. And a branch
     that differs only in hidden text is one an agent should hear of.
   - **Jason, 2026-10-21: "choose docx4j's rule."** `branchText` is docx4j's `normalized` again. A test holds
     that branches differing only in hidden text, or only in inserted text, warn in every view, with
     `hidden` on or off. Deleted text is `w:delText` and is never compared.
   - **WD 0.29** (portfolio `b76886a`, 2026-10-21) writes the ruling into REQ-307: a branch's text is "every
     `w:t`, `m:t` and `a:t` it holds, in document order, in every view and whether or not it is hidden", so
     the warning depends on neither the view nor `hidden`. Its `[PROBE]` cites docx4j `198d015a3`, the suite
     copied here, so no copy is needed.
3. **Run boundaries** follow `officeOffset` (section 15.5).
4. **A move half its story has no piece for** (one in a text box, whose paragraphs' story is the body
   around it) is resolved as the plain insertion or deletion it stands for, as `acceptAllRevisions` resolves
   it. docx4j's plan leaves such a half where it is.
5. **Not yet** (section 5's statements, pending in the suite):
   - `fields: update` (REQ-506) and `embedded: true` (REQ-512) are refused with a `TextOptionError`, reason
     `not_implemented`. docx4j's `math: unicodemath` and `symbols: unicode` are refused as docx4j refuses
     them.
   - An equation is its `m:t` text in document order inside `$...$` or `$$...$$`, REQ-604's form for one
     that can't be converted, until phase 5b ports a converter.
   - A chart or SmartArt contributes nothing, and raises nothing, until phase 5c. Legacy WordArt is read: a
     one-paragraph text box.
   - An `altChunk` is never expanded until phase 5e. It raises `altchunk.not_expanded` with its content type,
     under `altchunks: true` as under `false`.
6. **Strict documents** aren't read (REQ-203, CR-001 section 17.6). The four in docx4j's test resources fail to
   unmarshal, as they do for every reader here.
7. **Dates** are written as the package wrote them, from the calendar's fields (docx4j's `toXMLFormat`).

### 15.7 Cost (section 4.4's measurement)

Measured on the editor's `ms-docx-250.docx`, read from its checkout and not copied here (section 4.4); Node 22,
the median of five:

| Reading | Time |
|---|---|
| `Texts.of(pkg)`, a fresh context, parts not unmarshalled | 1.44 s (accepted), 1.54 s (original), 1.34 s (markup) |
| of which `Texts.contextOf`, the private parse of the main part above all | 1.23 s |
| `Texts.of(pkg)` with the main part unmarshalled, as the editor holds it | 314 ms (accepted), 306 ms (original), 203 ms (markup) |
| `Texts.of(pkg)` under a context made once | 198 ms |
| `Texts.of(pkg, paragraph)` under a context with its plan made | under 1 ms |
| `Texts.of(pkg, paragraph)` with no context, the main part unmarshalled | 112 ms (the plan) |
| `PlainText.of` | 3 ms |

The document reads as 6,684 blocks and 498,215 characters, and gives 304 warnings, all `field.no_result`
(index entries, which have none). Unmarshalling the main part (`getBody()`) takes 1.40 s, so a reading costs
the editor about a fifth of what the document's own load does. Section 8's per-package cache isn't needed.

### 15.8 Tests

- **`text-model.test.mjs`** (42 tests):
  - docx4j's `TextsTest`, less `strictAsTransitional`;
  - its `TextsTocTest`;
  - its `TextsPhase2Test` where the statement is phase 2's: the table forms, the listed format's headers,
    metadata, the glossary, images and describers, WordArt, bound values, page markers, `layout: indent`, the
    package unchanged, and an equation as its text;
  - this package's own: the byte-for-byte save; `officeOffset` against `Paragraph.text` over the probe
    (every run with an offset, in two views); hidden text as the gap between offsets; the part overloads
    under one context concatenated equal to the package's text, the view a context is bound to; the
    content overload; the JSON; REQ-307's rule as Jason ruled it (section 15.6, item 2).
- **`text-extraction.test.mjs`**: the suite with the engine (the counts above, and every pending row naming a
  statement the engine doesn't claim); the whole-document goldens as section 15.3 holds them; the agreement
  test over 147 fixtures. The phase 0 test with no engine stays, and checks the runner's pending report.
- **`numbering.test.mjs`**: `LevelOwnerTest`'s text-model half, `theTextModelNumbersAsWordDoes` and
  `theTextModelsCountIsTheLabels`. The three documents' labels from the text model are Word's, and each
  `TextNumbering`'s value is its label's count.
- **A sweep**, not committed: the 579 `.docx`, `.docm` and `.dotx` files of this repository's `test/` and
  docx4j's test resources, in all three views with every option phase 2 takes, through `PlainText.of` and
  `JSON.stringify`. In 15.6 s, 42,664 blocks, no exception but the Strict four.

### 15.9 What phase 2 leaves

- **Phase 3**, Markdown (`MarkdownExporter`, `blocks`): the 54 rows waiting on REQ-703. *Done 2026-10-21,
  section 16.*
- **Phase 4**, the readers:
  - `outline()` on the model;
  - text-box `Paragraph` views at `textbox:` addresses, and `pkg.paragraphAt` resolving `footnote:`,
    `endnote:` and `comment:` (D4);
  - `Paragraph.text` in check 48's characters, `officeOffset` with it;
  - ED-009. *Done 2026-10-21, section 17.*
- **Phase 5**, a to e, each on Jason's go.
- **Phase 6** (D8 c): the block-model parity goldens. They will meet sections 15.5 and 15.6's departures: run
  boundaries where `Paragraph.text` holds more, and the content overload's part.
- **REQ-303 by URI**, if Jason wants it (section 15.3): a reader in the objects package for each `mc:Choice`'s
  source bindings, then `selectedBranchOf` over it.

## 16. Phase 3: Markdown (implemented 2026-10-21)

Jason, 2026-10-21: "start CR-012 phase 3".

### 16.1 What was built

All three modules are in `src/model/text/`, exported from `./model` and `.`:
- **`MarkdownExporter.mts`**: docx4j-markdown's `MarkdownExporter` and `MarkdownExportOptions`, at
  `VERSION_17_3_4`. Their main sources haven't changed since `d9acdf5e2`, before the suite's `198d015a3`.
  - `export(pkg)` reads the package under `options.textOptions`.
  - `export(result, pkg?)` writes a result under the options it was read with. The package, where given,
    is asked for the quote style's indent.
  - `blocks(...)` (section 16.4, item 5).
  - The static forms, `MarkdownExporter.export(...)` and `MarkdownExporter.blocks(...)`, use the default
    options, section 4.1's form.
  - `MarkdownExporter.frontMatter(result)` is REQ-704's YAML.
  - `MarkdownExportOptions` holds `textOptions` and `view`, its alias, and `imageDestination` (section
    16.4, item 2).
- **`WmlToMarkdown.mts`**: docx4j's `WmlToMarkdown`, which builds the Markdown tree from the block model:
  - headings by outline level, not style name;
  - lists by the numbering model, with REQ-703's interrupted-list rules: a margin paragraph ends the list,
    which resumes at Word's count; an indented paragraph continues the deepest item it reaches; an empty
    paragraph leaves the list alone; an adjacent list takes the other delimiter;
  - a label level as a bold label;
  - code blocks from the code styles or a mono paragraph style; inline code, bold, italic and strikethrough
    where a run adds them to its style;
  - links; pictures with the describer's text;
  - notes as `[^1]` and `[^e1]` with their definitions after the body;
  - GFM tables: the `w:tblHeader` rows as the header, alignment from the header cells, a span padded, a
    cell's paragraphs `<br>` apart;
  - block quotes from the Quote styles, nested by the indent beyond the style's own;
  - thematic breaks; display math;
  - CriticMarkup in `markup`, with `markup_detail`.
- **`commonmark.mts`**: a port of commonmark-java 0.30.0's Markdown renderer, which docx4j serializes
  with (section 16.2). It covers `MarkdownWriter`, `CoreMarkdownNodeRenderer` and the Markdown renderers of
  its GFM tables, strikethrough and footnotes extensions, plus docx4j-markdown's math renderer, for the
  nodes `WmlToMarkdown` builds. commonmark-java is BSD-2-Clause. Its notice is kept in the file, and
  `NOTICE` names it.

### 16.2 The renderer: a port, not a dependency

docx4j writes a commonmark-java tree and renders it with commonmark-java's `MarkdownRenderer`. So the
escaping, the list markers, the block separators and the line prefixes in docx4j's output are
commonmark-java's.
- **The alternative** was a JavaScript Markdown library. It would write its own escaping and markers, not
  commonmark-java's. The suite would mostly not see the difference, since REQ-1201's normalisation strips
  `*`, `_`, `\`, `{`, `}`, `$` and white space. But two ports' Markdown would differ for the same document.
  And `package.json` would gain a dependency where the runtime has `fflate` alone.
- **Ported:** the renderer's five classes docx4j uses are 1,032 lines of Java with their comments. The
  port leaves out the nodes docx4j never builds (indented code, HTML blocks, soft breaks, inline footnotes)
  and is 649 lines of TypeScript, the licence included. No dependency was added.
- **The result is docx4j's Markdown byte for byte** wherever the block models agree (section 16.5).

### 16.3 What the suite says

**786 rows pass and 798 pend.** The adapter writes Markdown for format `md`, with the package, as docx4j's
adapter does, and claims REQ-703 and REQ-704 besides phase 2's statements. Every one of the 51 rows that
waited on REQ-703 alone passes:
- case 21's six Markdown rows: a link's target, from the relationship and from the field code;
- case 56's 30 rows: the interrupted list's tokens;
- case 64's 15 rows: the links' texts.

What still pends is section 15.3's table less those 51 rows. REQ-1203 now holds 12: the three Markdown
goldens wait on it as the nine plain-text ones do.

**The goldens.** The test holds the Markdown goldens as it holds the plain-text ones (section 15.3):
- the external and structure probes' Markdown is exact;
- the main probe's differs only in case 6's block (REQ-303) and phase 5's: the equation (32), the chart
  (34), the SmartArt (35) and the chunks (43 to 47).

So 8 of the 12 goldens are exact.

### 16.4 Departures from docx4j

1. **Async.** `export` and `blocks` return promises, because a picture's bytes are read from its part
   (`getBytes()`) and `Texts.of` is async. `PlainText.of` stays synchronous.
2. **`imageDestination`, not `imageDirPath` and `imageTargetUri`.** Nothing outside `./node` writes a file
   (CLAUDE.md's rule). Where docx4j writes each image to a directory, a host here passes a function. It
   is given the bytes, the content type, the part, the picture's number and docx4j's file name
   (`image1.png`), and it returns the link. The default is docx4j's: a data URI.
3. **An SVG picture's data URI holds the part's bytes as stored.** docx4j's holds the SVG re-serialized
   from its `XmlPart`, with the attributes in another order. REQ-703 leaves destinations to the
   implementation, and the suite's runner compares them as `…`.
4. **One `export` for a package or a result.** docx4j's three overloads are `export(source, pkg?)`.
   docx4j's deprecated `TrackedChangesPolicy` isn't ported: the view is the option.
5. **`blocks(...)`** is this package's, the editor's ask (sections 4.4 and 11). It gives the front matter,
   each block with its Markdown, and the whole. Joined, the front matter and the blocks' Markdown are
   `export`'s.
   - A block's Markdown is whole lines, from the start of the line its first character is on to the
     next block's, with the blank line after it.
   - A block that writes nothing has `''`: an empty paragraph, or a code paragraph merged into the fence
     before it.
   - Where a block begins is recorded as the renderer writes. Each node made for a block carries the block
     as its `tag`, and the writer notes the line its first character lands on.
6. **Not here:** docx4j's Markdown importer (`MarkdownImporter`, `MarkdownToWmlVisitor` and `LatexToOmml`).
   It turns Markdown into WordprocessingML, which isn't text extraction. Math as LaTeX waits on phase 5b,
   and until then an equation is its `m:t` text between the delimiters (section 15.6, item 5).

### 16.5 Checked against docx4j itself (a sweep, not committed)

docx4j-core and docx4j-markdown were built from a read-only export of `198d015a3`, with `mvn package` and
nothing installed into the shared repository. A runner wrote docx4j's Markdown of each of the 284 `.docx`,
`.docm` and `.dotx` files of `test/` in five readings:
- `accepted`, `markup` and `original`;
- `accepted` with `metadata: true`;
- `markup` with `markup_detail: author_date` and `comments: true`.

That is 1,420 exports, each read with `export(result, pkg)` as the adapter reads it. This package wrote
the same in the same way.
- **1,290 are byte-identical.**
- **1,320 are identical once image destinations are masked.** Of the 497 pictures, 467 point to the same
  data URI. The other 30 are one SVG picture in each of the three files of check 38b and the three of check
  47, in five readings each (section 16.4, item 3).
- **The other 100 differ only in content that phase 5 or REQ-303 governs**, which the plain text leaves
  pending too:
  - LaTeX (5b): docx4j-python's artefact 8 in six copies, CR-043's three equation fixtures, and
    `loadAndSave.docx`, which also has a chart;
  - charts (5c): `charts/waterfall.docx`;
  - REQ-303: check 50's rebound prefixes;
  - the probe in its eight copies: case 6, and phase 5's cases.

The tests' own expectations were checked the same way: block quotes with and without the package, the
thematic break, emphasis, the escaping case, a mono document default and a code fence. docx4j writes the
same strings.

### 16.6 Cost

On the editor's `ms-docx-250.docx` (section 15.7; Node 22, the median of five, a result read once under a
context), the Markdown takes 62 ms with `export(result, pkg)` and 53 ms with `blocks(result, pkg)`, against
3 ms for `PlainText.of`. That is 693,135 characters of Markdown, and 4,109 of the 6,684 blocks write any.
Joined, the blocks are the export.

### 16.7 Tests

- **`markdown.test.mjs`** (43 tests):
  - docx4j's `MarkdownTextModelTest`, all 19 of its tests;
  - its `MarkdownExportTest`, all 11. `markdownSignificantTextIsEscaped` reads its Markdown back through
    docx4j's importer, so here it compares docx4j's string instead;
  - its `MarkdownExportExtensionsTest`, its 9 tests in 5. The image tests import Markdown, so here they
    build the picture;
  - its `MarkdownAlternateContentTest`: built, loaded kept, and loaded with `mcePreprocess: true`;
  - this package's own: block quotes with and without the package, the thematic break, emphasis, two of
    `blocks()`, REQ-204, and the options.
- **REQ-204** is tested on the three probes. After a Markdown export in every view, with metadata, every
  story, hidden text, list labels and field codes, no part is unmarshalled and each probe saves byte for
  byte as before.
- **`text-extraction.test.mjs`**: the counts above. The goldens test reads the Markdown goldens too.
- 1,097 tests pass.

### 16.8 What phase 3 leaves

- **The editor** can replace its own writer (ED-008 P3) with `blocks()` once a release carries phase 3.
- **Phase 6** could hold the Markdown too: section 16.5's runner as a harness, its outputs as goldens.
- Phases 4 and 5 are as section 15.9 has them.

## 17. Phase 4: the readers (implemented 2026-10-21)

Jason, 2026-10-21: "start CR-012 phase 4". It went as section 7's row and section 15.9 have it. One question
came up first: `outline()` going async. The editor was asked ("ask the editor for its opinion on outline()")
and Jason decided it (section 17.6).

### 17.1 One run reader: `Paragraph.text` is Office JS's (D2, D6, section 6.2)

`Paragraph.text` no longer calls the objects package's `textOf`. It is the text of its segments
(`segmentsOf`, `tree.mts`), the same reader every edit, `Range` and `search` use, so there is one text and
one set of offsets.
- **Office JS's characters** (`officeItemText`, check 48):

  | Item | Character |
  |---|---|
  | footnote or endnote reference | U+0002 |
  | the note's own mark (`w:footnoteRef`, `w:endnoteRef`) | U+0002 (check 51) |
  | `w:br` | U+000B |
  | page break | U+000C |
  | column break | U+000E |
  | `w:cr` | U+000D |
  | `w:ptab` | `0` |
  | non-breaking hyphen | U+001E |
  | optional hyphen | U+001F |
  | any `w:sym` | `(` |

  A comment reference, a field's code and a picture add nothing.
- **Word's default view** (section 6.2, Jason's question 2): the accepted text, with hidden text left out.
  Hidden means a run's own `w:vanish`, else its paragraph style's and character style's: the text model's
  rule (REQ-507), and Word's in check 48b case 20. It is decided by `PropertyResolver.isVanishedByStyles`,
  cached per style pair, and `hiddenRunsOf`.
- **An equation** (`m:oMath`, `m:oMathPara`) is one segment, its text as Word's (`mathTextOf`, `mathText.mts`;
  checks 48 case 17 and 51):
  - each letter is in Unicode's mathematical alphabet for its run's `m:sty` and `m:scr`, Greek capitals and
    nabla included, and each digit upright in its script's family;
  - a hyphen-minus is the minus sign U+2212;
  - `m:nor` text is as stored;
  - each structure is `,`, its arguments a `-` apart, then `.` (a fraction a over b `,𝑎-𝑏.`), its operator and
    delimiter characters not written, and a degree `m:degHide` hides left out.
- **`Body.text`** is `body.text`'s form in Word's default view (checks 30, 31 and 51):
  - each paragraph's text is followed by `\r`, the last paragraph's left out;
  - in a table a row's cells are a `\t` apart, a cell's last mark is not written, and each row ends with
    `\r\n`. Check 48's `\t` after every cell and row was All Markup's, with hidden text shown (section 17.11).

  `getText({ view: 'original' })` has the same form. A paragraph's `getRange('Whole').text` ends with its
  mark, `\r`, or `\t` for a cell's last paragraph. That mark is no offset: edits and `search` work on the
  text before it. `'Content'` ends with the text.
- **The other readers in section 4.2's first row** use `Paragraph.text` per paragraph:
  - `TableCell.text` and `value` (so `values`), a block `ContentControl.text` and `Comment.content` are their
    content's `Body.text`, the paragraphs a mark `\r` apart, as check 51 measured;
  - `Table.text`, this package's extension, keeps a line per paragraph;
  - a block control's `getRange()` is its first paragraph's, the mark at the end of 'Whole' (a `Range` is one
    paragraph's; Office JS's holds the whole control, check 51).
- **Agreement with Word.**
  - All 23 paragraphs of check 48's file equal Word 365's `paragraph.text` in check 48b's run A, Word's
    default view.
  - All 25 of 48b's file equal its take 2.
  - Each 'Whole' range and `Body.text` equal check 48's, but for case 11, whose deleted text check 48 read
    in All Markup.

### 17.2 `search` by Office JS's rules (section 6.2, question 3)

`officeMatches` (`search.mts`) is the one search behind `Paragraph.search`, `searchMatches`, `replaceText`
and `Range.search`. It reads `Paragraph.text` with these rules:
- a picture is U+FFFC, a place a plain query doesn't match across and `^g` matches;
- hidden text is not there;
- an optional hyphen is passed over unless the query names it (`^-`).

A plain query takes Word's Find codes: `^f`, `^e`, `^l`, `^m`, `^t`, `^~`, `^-`, `^g` and `^^`. `^f` and `^e`
each match only their own kind of reference, though both read U+0002. A plain `-` matches a non-breaking
hyphen too. Wildcards read the same text with the codes untranslated. A regular expression
(`matchRegExp`, this package's extension) reads `Paragraph.text` itself. A paragraph with nothing but text
is searched as it stands, a fast path.

Word's own queries on its files:
- 12 of 12 hits equal run A's and 12 of 12 equal 48b take 2's;
- check 48's 41 give 35, every Find code among them. The other six are the hidden and deleted words, which
  check 48 read with hidden text shown, in All Markup.

### 17.3 ED-009's run content in a kept branch (section 12.2)

The segments read a kept `mc:AlternateContent` as its selected branch:
- **In a run**, a branch holding run items reads as those items at the run's offsets. One holding a
  drawing, a picture or an object, or content the model doesn't bind (DOM), is one object, as before.
- **Among the runs**, the element reads as the runs its branch holds.
- **The segments carry `alternate`**, so edits land in the branch, and the other branches are kept as they
  were read:
  - a run split inside a run-level branch splits the element as the editor's ED-009 section 3.4 (P2) does:
    the first piece keeps the element and its other branches, and a later piece gets an element of its own,
    the same branches with the selected one holding the rest and the others empty;
  - a tracked deletion writes the selected branch's `w:delText` and keeps the Fallback's `w:t` (ED-009 P3,
    `toDeletedText`);
  - an edit that empties the branch takes the element, every branch with it (item 4), at run and paragraph
    level.
- **Section 12.4's `NotSupportedError` is gone.** Each of its seven edits now gives the text a resolved
  load gives, the Choice holding the edit and the Fallback as read. `kept-branches.test.mjs` asserts this.
- **`runsOf`** reads a paragraph-level branch's runs too.

### 17.4 Text boxes at `textbox:` addresses (D4, D5), and the notes' and comments' addresses

- **`textBoxesOf(p)`** (`textBoxes.mts`) numbers a paragraph's text boxes as the text model's `anchored`
  walk does:
  - the accepted view's drawings, VML pictures and kept elements, the selected branch only;
  - a hidden run's and a field code's left out;
  - nothing in a chart, SmartArt, a picture or an embedded object;
  - legacy WordArt counted, with no paragraphs.
- **The addresses resolve both ways.**
  - `Body.elementAt` and `paragraphAt` resolve `body/3/textbox:0/1`. `addressOf` gives it back, stepping
    from a box's paragraph to its anchor.
  - An address that names nothing is `undefined`, never an error, as the editor asked.
  - Over every `.docx` in `test/` holding a text box, 129 of the 132 text-box paragraphs the text model
    reports resolve to the same `w:p` and give back the same address. WordArt is another 8, with no
    paragraph.
  - The other 3 are in a block-level element (`mc-fun`'s `txbx` probes), which `elementAt` doesn't step
    into: CR-013 phase 2's addresses.
- **D5: a text box's paragraph is read-only.** It reads as any paragraph does (`text`, `search`, `font`).
  `Paragraph.inTextBox` says it is one. Every write through it, a `Range` on it or its `Font` throws
  `NotSupportedError` before changing anything (`assertWritable`). Text boxes are not among the body's
  paragraphs, as check 42 found Office JS's are not.
- **`pkg.paragraphAt`** resolves `footnote:2/0`, `endnote:1/0` and `comment:5/0`: the note's or comment's
  body by its `w:id`, as the text model and `Comment` address them.

### 17.5 What was found on the way (defects in 0.5.0, fixed)

1. **`Range.font` writes formatted more than the span.** A span ending at a `w:t`'s end in a run holding more
   (a tab, more text) formatted the rest of the run too: bold on `lat` in `flat⇥really` bolded `⇥really`. A
   write now isolates the span's runs, as a tracked deletion does (`splitRunsAround`).
2. **A `Font` read split runs.** Reading `range.font.bold` split the runs at the range's edges. `Font`'s
   holders now take a write flag, and a read splits nothing.
3. **`Paragraph.insertContentControl` linked the new control's PARENT into itself.** The builders' `sdt()`
   relinked the paragraph before its parent was read, so the control's PARENT was its own content. Every
   PARENT climb through such a control ran out its guard, so `addressOf` of its paragraph was `undefined`.
   An unguarded climb looped, which is how phase 4's `inTextBox` found it.

### 17.6 `outline()` on the model (D3), async

The text model's reading is async: building a `TextContext` reads parts privately. `Body.outline()` was
sync, and the editor called it synchronously four times.
- **Asked of the editor** (2026-10-21). Its answer (ED-008 section 8.7) was (a), both async: one definition
  of a paragraph's text, and no second behaviour hidden behind a context argument. Its calls are in
  `readTree` callbacks, which take async functions, and its panel moves to a `useEffect`.
- **Its conditions:**
  - a text-box flag on each entry;
  - `elementAt` over a `textbox:` address returns `undefined` rather than throwing;
  - the cost reported (section 17.8).
- **Jason took (a).**
- **What it is now.**
  - `Body.outline(options?, context?)` and `pkg.outline(options?, context?)` return Promises. They take
    `Texts.of`'s options and read under one context.
  - Each paragraph's text is the model's (`TextBlock.text`): hidden text out unless `hidden: true`, a
    deleted mark joined, the view asked for.
  - A text box's paragraphs follow their anchor, or the table it is in, flagged `textbox: true`.
  - The shape is otherwise the same.
- **No import cycle.** `Body` can't import the text model, which imports it. So the text model registers
  its reader (`model/text/outline.mts`), as the comment API registers itself, and the package class loads
  that module.

### 17.7 Departures and choices, recorded

- **`TrackedChange.text` keeps docx4j's characters.** The revisions goldens hold docx4j's text (`\n` for a
  break, nothing for a note reference), so a tracked change's text, a row's and a section's are read with
  `segmentsOf`'s `characters: 'textOf'`, the reader as it was before this phase. Section 6.2 had them
  follow `Paragraph.text` unless a check said otherwise. The goldens are that check.
- **An equation in an edit.**
  - A span may take an equation whole, untracked.
  - A span that cuts one, an insertion inside one, or any tracked edit taking one throws
    `NotSupportedError`: its math runs' own revisions are nothing this package writes. Since CR-002 section 62.3
    (2026-10-23), a tracked deletion takes one whole in Word's form, a `w:del` in each math run and structure, as
    Word 365's check 57 wrote it; a tracked `Paragraph.insertText` replacement taking one still throws.
  - A `Font` write over a span leaves the equation's runs as they are.
- **Hidden text in an edit** is an object to the span, as a picture is (CR-002 section 48): a deletion takes
  the hidden text strictly inside it, and an insertion beside it goes into the visible run. Word's
  behaviour is not measured.
- **`textbox:N` counts per paragraph.** The text model numbers a joined chain's boxes on from its first
  paragraph, so a box in a paragraph whose mark the view deletes is addressed differently by the two. None
  of the fixtures has one.
- **Not measured.** A note's own mark as U+0002, the math alphabets beyond case 17, a multi-paragraph
  cell's, control's or comment's joiner, and Office JS's search inside a text box. A short follow-up check
  could take them; nothing here waits on one.
  - **Check 51 takes the first three** (`test/README.md`, written 2026-10-21; Jason: "we'd better measure
    those 3 things against Word"). It also reads a block control's `Whole` and `Content` ranges, here its
    first paragraph's only, and the math structures. The text box search stays unmeasured. Run the same
    day: section 17.11.
- **Public behaviour that moves** with a release carrying this phase:
  - `Paragraph.text` and everything counted in it: offsets, `search`, `Range` and the editor's spans (its
    install, section 4.4);
  - `Body.text`'s joiners;
  - `segmentsOf`'s and `textOfView`'s default characters;
  - `outline()` becomes async.

### 17.8 Cost, on the editor's `ms-docx-250.docx` (Node 22, the median of five)

| Reader | 0.5.0 | Phase 4 |
|---|---|---|
| `Body.text` | 14 ms | 16 ms |
| `Paragraph.text`, all 9,178 | 13 ms | 14 ms |
| `body.search('the')` | 34 ms | 38 ms |
| `Body.outline()` | 16 ms (sync) | 198 ms under a context made once; 355 ms with a fresh context |

`outline()` costs what the text model's reading costs (section 15.7's 198 ms under a context). It is the
"tens of ms or more" case the editor named. Its remedies are its own `touches()` gate, or an outline per
block under the context: its choice. The sweep took 8.7 s over the 608 loadable `.docx` files of `test/` and
docx4j's test resources, every paragraph's text and whole range, `Body.text` in both views, three searches,
the headers and footers, and `pkg.outline()`, with no exception. The other four are Strict, which nothing
here reads.

### 17.9 Tests

- **`readers.test.mjs`** (12 tests):
  - check 48's and 48b's files against Word 365's JSON, paragraph for paragraph, the whole ranges and
    `Body.text`;
  - check 51's file against its JSON: every paragraph and whole range, `Body.text`, the cell, the controls,
    the comment, the notes, the equations;
  - search, against all of Word's queries;
  - hidden text read and edited;
  - equations: the alphabets, a whole deletion, the refusals, a format;
  - the `textbox:` agreement over every fixture with a text box;
  - D5's refusals, one per kind of write, and addresses naming nothing;
  - the notes' and comments' addresses;
  - `outline()`: its text boxes, options, view and context, and REQ-204;
  - the three defects of section 17.5.
- **`kept-branches.test.mjs`**: section 12.4's refusal test became ED-009's: the seven edits in the branch
  (equal to a resolved load), a tracked replacement, an emptied branch, and the run-level element's
  replace, split, tracked deletion, whole deletion and drawn branch.
- **Moved because the measured text moved:**
  - `content`, `content-c`, `office-js` and `tracking`: `Body.text`'s `\r` and `\t`;
  - `html`: a break U+000B;
  - `text-model`: `officeOffset` in Office JS's characters, hidden text outside `Paragraph.text`;
  - `tracking`: an equation's range is its text;
  - `tracking` again: a search across a picture takes `^g`;
  - `mc-fun`: a block-level element in a cell is in neither the cell's paragraphs nor its value, where
    `textOf` read it into the value.
- **`check48/build.mjs`** exports its files' bytes (`check48Bytes`) and writes them only when run, so the
  tests read check 48's file without it being committed.
- No suite row, agreement comparison or golden moves. 1,117 tests pass.

### 17.10 What phase 4 leaves

- **The editor's install.** `Paragraph.text`'s characters, hidden text and `outline()`'s Promise (sections
  4.4, 6.2 and 17.6).
- **CR-013 phase 2.**
  - A block-level element's paragraphs, rows and cells for the content API, and their addresses: the three
    text boxes of section 17.4.
  - The audit's `textOf` question is moot for `TableCell.text`, `Table.text` and `ContentControl.text`,
    which no longer call it.
- **Text boxes in `search` and `replaceText`, and writes into text boxes** (section 9).
- **Ranges across paragraphs**: CR-014, proposed (section 17.12).
- **Phases 5 and 6**, as section 15.9 has them.

### 17.11 Check 51's answers (2026-10-21)

Jason ran check 51 in Word 365 the same day, in Word's defaults, with a screenshot of the equations (`test/README.md`
check 51; his JSON is `test/fixtures/check51/51-text-word365.json`). It answered section 17.7's three, and two
things more:
- **The joiner is `\r`.** A cell's `value` and `body.text`, a block control's `text` and a comment's
  `content` are their content's `body.text`. They moved from `\n`.
- **A note's own mark is U+0002**, as implemented.
- **The equations.**
  - Word draws Greek capitals and nabla italic too. I had them upright.
  - A digit takes its script's upright family: bold under bold italic, sans-serif under sans-serif.
  - A hyphen-minus is U+2212.
  - A structure is written `,`, its arguments a `-` apart, `.`. All of it is in `mathText.mts` now.
- **`body.text` ends a table row with `\r\n`** in Word's default view: cells a `\t` apart and nothing after the
  last. Checks 30 and 31's saved `body.text` agree, every row `\r\n`. Check 48's `\t\t` was read in All Markup
  with hidden text shown, so the row's end depends on the view, and section 6.2's rule, Word's default view,
  takes `\r\n`. `Body.text` moved.
- **A block control's range** in Office JS holds all its paragraphs (`CCP1\rCCP2\rCCP3\r` for 'Whole'). Here a
  `Range` is one paragraph's, so it held the first. That is the content API's shape since CR-002, not a
  character question. Section 17.12 makes it read as Word's and refuse writes, and CR-014 proposes ranges across
  paragraphs. A one-paragraph control's 'Whole' range ends with its mark, as Word's does.

Every paragraph and whole range, `body.text`, the cell, the controls' text, the comment and the notes of check
51's file now read as Word's. `readers.test.mjs` holds them to the JSON. The tests that read the joiners and
`body.text` over a table moved with them: `comments`, `content-c`, `customxml`, `tracking`. An equation's
range in `tracking` is its structure's text, `,𝑥-2.`. 1,117 tests pass.

### 17.12 A block control's range across paragraphs: read as Word's, writes refused (2026-10-21)

Jason asked why a `Range` here is one paragraph's where check 51's is not, and whether we should align. The answer:
CR-002 scoped it so, for phase B's edits, without a measurement, and a control's range was the first paragraph's,
silently. He accepted both recommendations: CR-014 proposes ranges across paragraphs, and this stopgap went in
here ("yes please").
- **`SpanningRange`** (`Range.mts`) is what `ContentControl.getRange('Whole'|'Content')` gives for a block control
  of more than one paragraph:
  - its `text` is the control's `Body.text`, 'Whole' with the last paragraph's mark: check 51's
    `CCP1\rCCP2\rCCP3\r` and `CCP1\rCCP2\rCCP3`;
  - `paragraphs` are all of them, `search` finds over all of them, and the tracked changes and comments are all
    of theirs;
  - `font` reads the first run's.
- **Every write throws `NotSupportedError` naming CR-014**, before changing anything: `text`, `insertText`,
  `delete`, `font`, the style, `insertParagraph`, `insertOoxml`, `replaceText`, `insertComment`,
  `insertContentControl` and `hyperlink`. The control's own verbs (`text`, `insertText`, `insertParagraph`,
  `clear`, `delete`) act on all of it, as they did.
- **`getRange('End')`** is the last paragraph's end, for any control, where it was the first paragraph's.
- **Left as they are** (CR-014's): `Comment.getRange()`'s array, and `TrackedChange.getRange()` for a change across
  paragraphs (its first paragraph's part).
- `readers.test.mjs`'s check 51 test holds the range to Word's text and each write to its refusal. 1,117 tests
  pass.

### 17.13 The editor's answer on `outline()`'s cost: an outline per block (2026-10-21, implemented)

The editor recorded phase 4 for its install (ED-008 section 8.8). On `outline()`'s cost, section 17.8's 198 ms
under a context, it chose an outline per block over its `touches()` gate.
- **Why.** Its panel's rows are per block, and every keystroke touches its paragraph, so the gate would fire on
  every keystroke. Memoised per top-level block, as its decorations and comment margin are, the panel would read
  one block's entry per keystroke.
- **Its ask:** an entry reader per block under a context, at section 15.7's sub-millisecond cost per paragraph,
  in either of two forms:
  - `Paragraph.outlineEntry(context)` and `Table.outlineEntry(context)`, returning `Body.outline()`'s entry
    shape;
  - or `Body.outline(options, context, { blocks })`, taking the blocks to read.

  The whole-document `outline()` stays for its companion and `pkg.outline()`.
- **Jason's go** the same day ("do CR-012 section 17.13 then CR-013 phase 2").

#### 17.13.1 What it is

**`Body.outline(options?, context?, { blocks })`**, the second form. A top-level block may be a paragraph, a
table, a block control or a block-level `mc:AlternateContent` (CR-013), so one method on `Body` covers them
all, where the first form would need a reader on every view. A block may give several entries anyway: a
table gives its cells' paragraphs, and a paragraph its text boxes' (and see the join below).
- `blocks` holds this body's top-level blocks, as indices into `content` or as views (a `Paragraph`, or
  `elementAt`'s `BlockElement`). Anything else is refused with a `Docx4JException`: an index out of range, a
  cell's paragraph.
- The result is `Outline`, the entries the whole outline gives those blocks under the same context and
  options, in document order whatever the order asked.

**The whole outline's answers, not a block read on its own.** A block read as content on its own
(`Texts.of(pkg, content, options, context)`) differs from the whole outline in 172 of 939 file-and-view
readings over the 313 `.docx` files of `test/` (the three views), in three ways:
- **A deleted mark** (an inserted one in `original`): the whole outline gives one entry for the two paragraphs,
  at the first's address, and none for the second. Read alone, the first has its own text only, and the
  second an entry of its own.
- **A table of contents** under `toc: false` (D12): its entries are inside a field begun in an earlier
  block, so the whole outline leaves them out. Read alone, they are there.
- **Moves**, which need the plan's pairing of their halves; under the context's plan they agree.

Two additions make them agree:
- **Joins.** A paragraph the view joins to the paragraph before it gives no entry. Its text is in that one's,
  whose entry lists it in a new `joined` member: the addresses of the paragraphs joined to it, in order. The
  whole outline carries `joined` too. It is the dependency a memo needs: an edit to `body/25` changes
  `body/24`'s entry when `body/24` lists it. `TextBlock.joined` holds the same, out of the JSON (REQ-706's
  stays docx4j's), as `source` is.
- **The fields open where a block begins.** `Extractor.fieldsAtBlocks` walks the body's blocks once, reading
  only field characters and instructions (`fieldsOnly`: paragraphs emit nothing, a run reads nothing else).
  It gives each block the complex fields open where it begins, which seed the block's reading.
  - The context keeps the result per container and options (`TextContext.blockStarts`, shared with its
    siblings), so it is made once per context.
  - One reading still differs, and no file has it: a table of contents' code across paragraphs under
    `field_codes: true`. The whole walk takes the code out of the paragraph it began in; a block reading
    can't reach back.

**The caller's context is left as it was.** The blocks are read under a sibling of the context (its trees and
plan, its own note numbers and list counts), so a reading in any order numbers no note. A notes part read
afterwards under the context still has the references' order. The plan is made in the context itself first,
so the siblings share it.

#### 17.13.2 The plan's cost

The per-keystroke cost is what a context costs, since a context is a snapshot (section 15.7: "after the package
changes, make another"). On `ms-docx-250` its plan cost 97 ms, of 125 ms for a fresh context and one block.
- **Where the time went.** Most of the plan's cost was `textBoxesIn`, the walk `trackedChangesOfStory` makes
  for each story's text boxes. It visited every object in the tree, element names (QNames) and properties
  included.
- **The fix.** It no longer descends into an element's `name` or into `pPr`, `rPr`, `tblPr`, `tblGrid`,
  `trPr`, `tcPr`, `sectPr`, `sdtPr` and `sdtEndPr`, which hold no text box.
- **Checked.** Over the 2,957 stories (bodies, headers, footers, notes, comments) of every `.docx` in
  `test/` and docx4j's test resources, it finds the same 1,245 text boxes, each in the same branch, and
  visits 38% fewer objects. The plan falls from 97 to 39 ms.

#### 17.13.3 Cost, on the editor's `ms-docx-250.docx` (Node 22, the median of seven)

| Reading | Time |
|---|---|
| `Texts.contextOf(pkg)`, the main part unmarshalled | 7.6 ms |
| its plan (`accepted`) | 39 ms (97 ms before section 17.13.2) |
| the first `{ blocks }` call under the context: the fields scan | 18 ms |
| each `{ blocks: [i] }` after it | 0.1 ms |
| a fresh context and one block | 63 ms (125 ms before section 17.13.2) |
| `Body.outline()` under the context | 187 ms |

So per keystroke, a fresh context and the edited block cost a third of the whole outline under a context made
once, and a quarter of the whole outline under a fresh one (233 ms now, 355 ms in section 17.8). The editor
can also keep a context for as long as nothing changes: the panel's first paint reads every block under one
context at the whole outline's cost.

#### 17.13.4 What an entry depends on, for a memo

A block's entries depend on:
- its own content;
- the paragraphs it lists in `joined`;
- the view's plan, which a tracked change anywhere can move (a move's other half);
- the fields open where it begins.

Only the second is local, which is why `joined` is there. An edit that adds or removes a field character, or
a tracked change with a counterpart elsewhere, can move the entries of other blocks. After either, re-read the
whole outline. The editor's tree knows when an edit is one of those, and this package doesn't.

#### 17.13.5 Tests

- **`readers.test.mjs`** (13 tests), a test for section 17.13:
  - the six files where a block read alone differs: every block read alone, last to first, under one context,
    and all of them in one call, each equal to the whole outline, in five option sets;
  - the joined entry and its `joined` member, and the joined paragraph giving none;
  - the caller's context numbering no note;
  - a table of contents' entry left out unless `toc: true`;
  - blocks given as views, in document order, and the two refusals.
- **Over every `.docx` of `test/` and docx4j's test resources** (605 files, six option sets: the three views,
  `toc: true`, `field_codes: true`, and markup with hidden text and field codes): every block read alone, and
  all in one call, equal the whole outline in all 3,630 readings, 80,886 block reads. A scratch script, not
  a test, since it takes minutes; the six files above are the ones where it found differences before.
- The pruned walk is held by the revisions goldens (`revisions-parity.test.mjs`, every change of every
  story's text boxes) and the `textbox:` agreement test.
- No suite row, agreement comparison or golden moves. 1,118 tests pass.

## 18. A control showing its placeholder reads as empty (proposed 2026-10-22)

*Opened from check 53 (`test/README.md`; CR-014 section 9.7), at Jason's word, 2026-10-22, to schedule later. Measured
by check 58 and implemented 2026-10-23 (section 18.1).*

**What Word does.** Office JS reads a content control showing its placeholder (`w:showingPlcHdr` in its `w:sdtPr`) as
no text. Measured on Word 365 (16.0.20326.20232), in both views:
- check 53, case 34, a block control holding Word's own placeholder text, `Click or tap here to enter text.`, in the
  Placeholder Text style: the control's `text` is `''`, its paragraph's `text` `''`, its 'Whole' range `\r`.
  `placeholderText` reads `null`.
- check 53, case 35, the same with five spaces, which is what Word itself writes when a control's content is
  deleted (check 52, cases 13 and 26): `''` alike.

**What this package does.** The Office JS readers (section 17: `Paragraph.text`, `Body.text`, `ContentControl.text`,
a `Range`'s text, `search`) read the placeholder's runs as text, and `placeholderText` returns them.

**Proposal.** In the Office JS readers, a control showing its placeholder holds no text, as a hidden run doesn't
(`hiddenRunsOf`): its runs become zero-width segments, so offsets, `search` and every edit agree.
- The text model (sections 14 to 16, docx4j's semantics) is not changed by this; what docx4j's text model reads of
  a placeholder is its own question, which is asked of docx4j first.
- Writing into such a control: Word replaces the placeholder and clears `w:showingPlcHdr`. This package's
  `insertText` on a control already handles a placeholder (CR-002 phase E); it is checked again here.
- `placeholderText` reading `null` without a `w:placeholder` part reference is to be looked at with it.

**To measure first:** a run-level control showing its placeholder (only block-level ones were), and the
placeholder's text in Word's `search`. *In check 58 (`test/README.md`, written 2026-10-23, not run): cases 11 and 12,
and writing into such a control (cases 20 to 22: `insertText` with `'Replace'` and `'End'`, block and run-level). This
package, through the Word shim: the placeholder reads as text and `search` finds it; `'End'` writes after the
placeholder text.* *Check 58, run 2026-10-23: a run-level control showing its placeholder reads as empty too (case 11:
its text `''`, its paragraph's `PLAIN11A  PLAIN11B`, `placeholderText` `null`). Writing into one replaces the
placeholder with `'End'` as with `'Replace'` (cases 20 to 22). `search` matches the placeholder's text, but each hit
reads `''` (case 12). K3, decided as recommended (Jason, 2026-10-23): a placeholder holds no text to search, as hidden
text holds none, a departure from Word's empty hits. The rest is as proposed:
`placeholderText` `null` with no `w:placeholder` part, and `insertText` replacing the placeholder at any location.*

**Size:** half a day, and a check.

## 19. A deleted paragraph mark reads as nothing in Word's default view (proposed 2026-10-22)

*Opened from check 53 (CR-014 section 9.7), at Jason's word, 2026-10-22, to schedule later. Measured by check 58 and
implemented 2026-10-23 (section 19.1).*

**What Word does.** In Simple Markup, Office JS's `body.text` leaves out a paragraph mark that is tracked as deleted.
Measured on check 53 (Word 365):
- `body.text` is 40 characters shorter than this package's reading of the same file;
- 37 of them are the two placeholders (section 18);
- the other 3 are the deleted marks of cases 25, 28 and 30: a deletion through a mark, a mark deleted alone, and a
  wholly deleted paragraph, whose text is already left out.

The paragraphs stay apart in the paragraph collection: case 25 lists `HEAD25A ` and `BODY25B` as two paragraphs. And
a collapsed deletion at such a mark touches both paragraphs (case 25's change range: two paragraphs, `''`).

**What this package does.** The story layout (CR-014's `story.mts`, which `Body.text` and a range's text read)
writes `\r` after every paragraph, its mark deleted or not.

**Proposal.** In the accepted view, a paragraph whose mark is deleted is followed by nothing in the layout.
- `Body.text`, a range's text across paragraphs, and a paragraph's 'Whole' range then read as Word's default view
  reads them.
- `Paragraph.markText` gives `''` for a deleted mark, so a whole range of such a paragraph ends with its text.
- The paragraph views, their offsets and the paragraph collection stay as they are, as Word's do.

**To measure first:** a range across a deleted mark (its `text` and `paragraphs`), and a deleted mark at a cell's
last paragraph, which Word never writes but a file may hold. *In check 58 (`test/README.md`, written 2026-10-23, not
run): cases 6 to 8 (a deletion through a mark, a mark alone, a wholly deleted paragraph between a range's ends) and 9 and
10 (a deleted mark on a cell's only paragraph, and on its last of two), with whether Word opens such a file.* *Check 58,
run 2026-10-23: as proposed. In Simple Markup a range's text reads nothing for a deleted mark (`HEAD6A BODY6B`,
`TWO7ATWO7B`, `PLAIN8A\rPLAIN8C` across a wholly deleted paragraph), its paragraphs listed apart. A deleted mark at a
cell's end reads as the cell's end (`\t`), and Word opened the file without a repair. Nothing left to decide.*

**Size:** half a day, and a check; the readers' tests (checks 48 and 51) have no deleted mark, so none moves.

### 18.1 and 19.1 Implemented (2026-10-23)

Jason, 2026-10-23: "one check 58 first", then K1 to K6 agreed as recommended. The text model (sections 14 to 16,
docx4j's semantics) is unchanged by both. These are the Office JS readers'.

**Section 18, a control showing its placeholder.**
- `inShowingPlaceholder(run)` (`tree.mts`) finds a control with `w:showingPlcHdr` up a run's `PARENT`s, run-level or
  block-level, and `hiddenRunsOf` takes its runs as hidden. So `Paragraph.text`, `Body.text`, `ContentControl.text`,
  a range's text and its offsets read no placeholder, and `search` finds nothing there (K3, a departure from Word's
  empty hits).
- `ContentControl.insertText` into such a control, block or run-level, clears `w:showingPlcHdr`, puts the text in the
  placeholder's place whatever the location, as Word does with `'End'` (check 58 cases 20 to 22), and drops the
  `PlaceholderText` character style from the runs it leaves.
- `placeholderText` reads the control's runs while it shows the placeholder. Word, with no glossary part to read,
  reads `null`. Kept, a departure, so that the setter's text reads back.
- `ContentControl.showingPlaceholderText`, Office JS's name (WordApiDesktop 1.3) for `isShowingPlaceholder`, added
  to the subset; Word 16.0.20326 gave it no value in checks 53 and 58.
- `Paragraph.font` of a paragraph whose only content is a placeholder reads the placeholder's runs, as Word's does
  (check 52 case 13 after Accept All: Word's bold filler), before the mark (CR-002 section 59).

**Section 19, a deleted mark.** `storyLayout` writes no `\r` after a paragraph whose mark is tracked as deleted
(`shownInDefaultView`), and `Paragraph.markText` is `''` for one. A cell's last paragraph keeps the cell's `\t`. So
`Body.text`, a range's text across paragraphs, and a paragraph's 'Whole' range read as Word's default view reads them,
and the paragraphs, their offsets and the paragraph collection stay as they are. `^p` doesn't match such a mark
(`searchMarks` reads `markText`). `Body.getText({ view: 'original' })` takes the original view's rule: a deleted mark
written, an inserted one not. Each view now reads what its resolution leaves; `tracking.test.mjs` had pinned the
original view with the inserted paragraph's mark.

**Held to Word.** `readers.test.mjs` holds the shim's run of check 58 to Word's Simple Markup run and its Edit run. The
differences it lists are K1's (cases 2 to 4), K3's (case 12) and K5's and K6's (case 13). In `ranges.test.mjs`,
check 52's cases 13 and 26 need no adjustment now: Word's emptied control, five spaces marked as its placeholder, reads
as this package's empty one. Check 53's case 33 (`body.text`'s length) is Word's, and cases 34 and 35 differ only by
`placeholderText` and Word's undefined `showingPlaceholderText`. Two new tests cover the rules themselves.
`npm test`: 1,494 pass.

## 20. Phase 6: the block-model parity goldens (implemented 2026-10-23)

Jason, 2026-10-23: "move this repo's parity test setup to the 17.3.4 release and cut CR-012's block-model goldens
from that release". docx4j 17.3.4 reached Maven Central on 2026-10-22 (tag `docx4j-17.3.4` at `8f455ebab`), with
`org.docx4j.model.text` in it, so D8 (c) no longer needs a branch build (section 6.1).

### 20.1 The parity on docx4j 17.3.4

- **The pom and the workflow.** `test/java/pom.xml` resolves the 17.3.4 release, and `.github/workflows/parity.yml`
  checks out `VERSION_17_3_5`, docx4j's development branch since 17.3.4 was released. CLAUDE.md,
  `test/java/README.md` and `test/golden/README.md` say so. `VERSION_17_3_5` is one commit past the tag
  (`74ca053d5`, the version bump), so the first weekly run should have nothing to report.
- **The goldens.** The 62 parity goldens, the 62 XPath goldens and the 96 revisions goldens were regenerated from
  the release jars, resolved from Central into a scratch Maven repository (`docx4j-core-17.3.4.jar`, SHA-256
  `70d6f1f4782732d5…`). Header fields aside, **no answer moved**. The revisions goldens recorded `a8bc6cda9`, the
  unpushed `VERSION_17_3_4` commit that completed docx4j CR-043 section 15; the release descends from it.
- **The weekly comparison** ignored every line holding `"date"`, `"docx4jCommit"`, `"docx4jVersion"` or
  `"docx4jCoreJarSha256"`. That was meant for the header, but it also dropped every listed change's `date` in the
  revisions goldens, so a moved date would never have been reported. In a text golden a revision's date sits on
  its run's line, and the whole run would have gone. The pattern now matches those four keys at the header's
  indent only. Over all 220 old goldens and the 282 new, it removes exactly the four header lines.

### 20.2 `TextHarness`

A fourth main class in `test/java` (`test/java/README.md`, "The text harness"). For every `.docx`, `.docm` and
`.dotx` under `test/fixtures/` and `test/text-extraction/`, at any depth, it records the result's metadata once and
four readings:

| Reading | Options |
|---|---|
| `accepted` | the defaults |
| `original` | `view: original` |
| `markup` | `view: markup`, `markup_detail: author_date` |
| `everything` | `include: headers, footers, comments, glossary`; `comments`, `hidden`, `field_codes`, `toc`, `list_labels`, `alt_text`, `metadata`, `page_markers` on |

- **What a reading holds:**
  - the plain text (`PlainText.of`);
  - every block docx4j's getters describe: address, kind, story, paraId, style, the flags, the revision count,
    indents, alignment, list label, outline level, `TextNumbering`, contextual spacing, border, the note's type,
    number and id, the simple form, a chart's title, header and rows;
  - each block's runs (kind, text, revision, flags, note and comment ids, the image and its description, ProgID,
    page number, formatting, link, math), fields and rows (cells with their span, merge and blocks);
  - the comments, and the warnings with all four selectors.
- **What it leaves out:** `getText()`, which is the runs' or the cells' text; `section`, which has no getter; a
  chart's `ChartDescription` (phase 5c can add it, as harness version 2); an image's tree object.
- **`everything` leaves two options off:** `embedded` and `fields: update`. They change what is read, not what is
  shown, and this package refuses both (section 15.6).
- **Size.** A value is written only where it isn't its default. A reading equal to an earlier one is written as
  `sameAs` (178 `original`, 161 `markup`, 50 `everything`). `Json.writeFolded` puts any object whose one line
  fits in 120 columns on that line, so a run is one line.
  - 282 goldens, 14 MB, about 1 MB deflated, none of it in the npm package (`files` is `dist`).
  - Check 20's family is 46 of the goldens and 6.8 MB: one document of Word's saved 46 ways. It is the place to
    trim if the size matters.
- **The documents:** the 252 committed under `test/fixtures/` and the 30 under `test/text-extraction/` (docx4j's
  suite, and the agreement test's documents outside CR-043's set, phase 0).
  - The Word checks' built files (`check48/`, `check51/` to `check54/`) are git-ignored and get no committed golden.
  - Compared by hand (section 20.4).

### 20.3 What the comparison found

On the first run 144 of the 282 documents differed. There were three causes.

1. **Run boundaries** (section 15.5, departure 3), in most of the 144. docx4j joins two neighbouring runs whose
   kind, revision, flags and formatting agree (`Extractor.addText`). This package also requires them to be
   contiguous in `Paragraph.text`. Examples:
   - a joined paragraph's runs from two `w:p`;
   - text either side of an insertion in the `original` view;
   - a bound value after the control's surface.

   The text is the same either way. The test joins both sides' runs by docx4j's rule before comparing, which
   discards the boundaries and nothing else. Every other difference below survives the join.
2. **A picture's `descr` and `title` where the element has none.** docx4j reads `""`, which is the schema's default
   (`CT_NonVisualDrawingProps`: `descr` and `title` are `default=""`) and what its JAXB getters return. This
   package read `undefined`. It is a defect here, fixed in `Extractor.image`: `''` for a DrawingML picture,
   `undefined` still for VML's, which has no default.
   - 180 readings of 45 documents hold such a picture, check 38's family above all.
   - `AltTextDescriber`, the plain text and the Markdown don't change, since an empty description and none are
     treated alike.
3. **Phase 5 and REQ-303,** in 20 documents. These are the same 20 that section 16.5's Markdown sweep found.
   - equations as LaTeX (5b): artefact 8 in six copies, CR-043's three equation fixtures, `loadAndSave.docx`, and
     the probe;
   - charts (5c): `waterfall.docx`, `loadAndSave.docx`, the probe;
   - SmartArt (5c): the probe;
   - an `altChunk`'s content (5e): three copies of the probe;
   - `Requires` by URI (REQ-303): check 50 and the probe's case 6.

   The test's `PENDING` table sets aside, on both sides, only what each statement governs:
   - an equation's run text, masked in the blocks and the plain text;
   - docx4j's `chart:`, `smartart:` and `altchunk:` blocks;
   - every `altchunk.not_expanded` warning;
   - the blocks and warnings at check 50's and case 6's addresses.

   Each flag must still set aside something that differs in some reading. So when a phase lands, the test fails
   and its entries go.
   - One block needed an address of its own, `tracked-changes-equations.docx`'s `body/12` in `markup` (`latexOnly`).
     Its two versions differ only in the accent, U+0305 deleted and U+203E inserted over the same `U`. docx4j's
     LaTeX tells them apart, so its markup is a deletion and an insertion. The `m:t` text doesn't, so this
     package writes one run, by the same rule over another text.
   - The plain text is compared, with equations masked, in every reading where nothing set aside differs.

**No other difference.** Every other block, run, field, numbering, row, cell, comment and warning is the same in all
four readings of all 282 documents. So are the plain text where it is compared, and the metadata.

### 20.4 Checked as well, not committed

- **The six built check documents** (48, 48b, 51, 52, 53 and 54), through the same harness and comparison. Only
  check 51's equations differ (5b).
- **docx4j's `bind-props.docx`** (docx4j `fe77bea88`, after the suite was copied: a control bound to a cover-page
  property shows the property). It agrees.
- **docx4j's other text-model commit since the copy,** `24642aa59` (a bound drop-down shows its item's text), has
  no document in docx4j's resources to read.

### 20.5 Tests

- `test/text-parity.test.mjs`, 283 tests:
  - the set: 282 goldens, harness version 1, the readings, `PENDING` naming goldens that exist;
  - one test per document.
- Nothing else moved: 1,441 tests pass.

### 20.6 What phase 6 leaves

- `PENDING`'s entries go with phases 5b, 5c and 5e and with REQ-303 by URI, each failing the test as it lands.
- The Markdown could be goldens too (section 16.8): `MarkdownExporter.export` per reading, a harness version 2. Not
  cut. The suite's Markdown rows and section 16.5's sweep cover it today.
- The registry entry `core-ts/CR-012.6` is in (portfolio `90fb193`, 2026-10-23).


## 21. No script-scheme link in the Markdown: docx4j CR-056 (implemented 2026-10-23)

*From docx4j-25's hand-off of docx4j CR-056, accepted 2026-10-23, phases 1 to 3 on `VERSION_17_3_5` (`84ee9741c`,
`67c44d66a`, `2933e63b7`). Jason, 2026-10-23: "yes, do it before the next release; as a CR-012 section".*

**The defect** (CWE-79, the one apache/poi#1455 fixed in POI). The Markdown export wrote a link's target as its
destination as it was. A `w:hyperlink` relationship target or a HYPERLINK field target of `javascript:alert(1)`
became `[text](javascript:alert(1))`, which runs script where a page renders the Markdown as HTML and doesn't
sanitize it. docx4j measured the same on 17.3.4.

**What applies here.** CR-056 covers docx4j's HTML, XSL-FO, Markdown and docx4j-tika outputs. Of those this package
has the Markdown alone.
- **Links (CR-056's first oracle): ported.**
- **Style IDs CSS-escaped in a stylesheet (its second): not applicable.** Nothing here writes HTML, CSS or FO.
- **Phase 3, altChunk links kept for the inspector: not applicable.** There is no inspector here.
- **The HTML import (`./html`): unchanged.** CR-056 leaves imports alone, and `webAddress` takes only `http`,
  `https` and `mailto` links already.
- **A picture's click target** (`a:hlinkClick`): docx4j drops the HTML's `<a>` around the image. The Markdown, here as
  in docx4j-markdown, writes a picture as an image and never with its click target. A picture inside a `w:hyperlink`
  is in the link's runs, which the rule covers.

**The port:**
- `LinkTargets` (`src/model/text/LinkTargets.mts`, exported), docx4j's `LinkTargets` line for line:
  - safe: no scheme (a relative path, a fragment, a UNC path), a drive path, or `http`, `https`, `ftp`, `mailto`,
    `file`, `news` or `tel`;
  - the scheme read as a browser reads it: leading controls and spaces ignored, tabs and line breaks dropped anywhere,
    case ignored, everything before the first `:` that comes before any `/`, `?` or `#`;
  - so a malformed scheme (`java script:`) is refused.
- `WmlToMarkdown.linked` writes a refused target's runs as text, with no link (docx4j's 10 lines).
- **Two departures, from what this package doesn't have:**
  - docx4j's JVM-wide property `docx4j.convert.out.linkSchemes` is `MarkdownExportOptions.linkSchemes`, an array.
    Its entries are added to the defaults, never removing one, and read as the property's are (trimmed,
    lower-cased, a trailing `:` dropped). This package has no properties file, and a host may export several
    documents under different settings (as `pkg.fonts.defaultTheme` stands for `docx4j.fonts.defaultTheme`).
  - docx4j WARNs once per document, naming the first refused target in an 80-character excerpt, and logs the rest at
    DEBUG. Here the first goes to the settable logger property resolution writes to (`setLogger`, `console.warn` by
    default), and the rest go nowhere: the logger has no DEBUG.

**Tests** (`markdown.test.mjs`): docx4j-core-tests' `LinkTargetsTest` (safe and refused targets, the scheme as a
browser reads it, the property as an argument, the excerpt), and docx4j-markdown's `MarkdownHostileLinksTest` (its
document of six links, three refused, built here as docx4j builds it). Added: the one warning per export, and
`linkSchemes` admitting a scheme.

**What it changes.** Nothing in a committed document. Over the 315 `.docx` committed under `test/` (check 55's save
among them), the text model reads 61 link targets: `https` 44, `file` 9, no scheme 6, `http` 1, `mailto` 1. None is refused, so no export moves,
and the Markdown still agrees with docx4j-markdown's byte for byte wherever it did.

**Next from docx4j:** CR-057 (alt text escaping, altChunk fetching), accepted with CR-056, isn't handed off yet. Alt
text reaches the Markdown here.

### 21.1 A CriticMarkup marker's author and date are text (2026-10-23)

*docx4j `30fb41024` (CR-056 section 13, the same day), which WD 0.33 writes into REQ-703 (docx4j-portfolio `da07eab`);
the portfolio session's note. Within Jason's go for CR-056 ("do it before the next release").*

**The defect.** In the `markup` view, under `markup_detail` `author` or `author_date`, a revision's or a comment's
author and date went out with the marker's braces as one raw HTML-inline node. So
`{++<script>alert(1)</script>: inserted++}` reached a renderer that allows raw HTML as markup. Measured here as in
docx4j, with an author of `<script>alert(1)</script>`. docx4j measured the other sinks a document value reaches, and
found them escaped already: body text, link text, alt text and a comment's text.

**Now.** Only the braces and operators are raw (`{++`, `{--`, `{>>`, `++}`, `--}`, `<<}`). The detail is a text node,
escaped as document text is (`{++\<script\>alert(1)\</script\>: inserted++}`), as docx4j's `open(revision, sink)` and
`detail(author, date, sink)` write it (`openMarker` and `detailText` here). A code block keeps the marker as one
string, where nothing is markup.

**WD 0.32** (portfolio `55fab92`) adds an inspector kind, `hyperlink.script`. This package has no inspector (section 1),
so it doesn't apply.

**Tests.** docx4j-markdown's `MarkdownHostileMarkupTest` in `markdown.test.mjs`, its document built here as docx4j
builds it: hostile body text, link text, alt text, a revision's author, and a comment's author and text, under each
`markup_detail`.

**What it changes.** Nothing in a committed document. The `markup` view's Markdown of the 315 `.docx` committed under
`test/`, under `author` and `author_date` (630 exports), is the same before and after: none of their authors or dates
holds a character Markdown escapes.

### 21.2 A script scheme behind character references (2026-10-23)

*Found by docx4j-python's CR-015 draft (its section 2.5 item 1, Q3), confirmed here in reviewing docx4j-python's
port the same day. Jason, 2026-10-23: "fix the Markdown link-target security hole the review found". As docx4j, which had the same hole
and fixed it the same day.*

**The hole.** A CommonMark parser decodes entity and numeric character references in a link destination, and the
writer here leaves `&` as it is, as commonmark-java's does. `LinkTargets.isSafe`, docx4j's rule, reads the target as it
stands, so four targets docx4j-python listed pass it:
- `javascript&#58;alert(1)`: no scheme, since a `#` comes before any `:`;
- `&#106;avascript:alert(2)` and `&#x6A;avascript:alert(4)`: no scheme, since `&` begins no scheme;
- `javascript&colon;alert(3)`: no `:` at all.

Each was written as a link, such as `[T](<javascript&#58;alert(1)>)`, which a renderer decodes into a `javascript:` link
(measured here on the Markdown; the rendering is docx4j-python's, with markdown-it-py and no URL check).

**Now, as docx4j's** (its CR-056 section 14, docx4j-25's fix of the same day, uncommitted there when this was written).
`LinkTargets.isSafe` is safe as written and safe with the target's character references decoded, so every output
refuses the same targets. `LinkTargets.decodeCharacterReferences`, docx4j's ported line for line, is public. It decodes as
CommonMark decodes a destination, once:
- decimal and hexadecimal references, U+FFFD for zero, out of range or a surrogate;
- the 45 named references that stand for one ASCII character (`&colon;`, `&sol;`, `&num;`, `&quest;`, `&Tab;`,
  `&NewLine;` among them).

Any other named reference, and an `&` that begins none, stays as written. The scheme is read as before, up to the
first `:` that comes before any `/`, `?` or `#`. So `&unknown;avascript:x` and `a&b:c/d` are refused as written, and
`&#106;avascript:` (whose `#` comes first) only once decoded. `&` elsewhere (`page.html?a=1&amp;b=2`,
`R&D/report.html`, `page.html#&#58;`) is safe, as is a reference that decodes to an allowed scheme
(`https&#58;//example.org`).

**Tests** (`markdown.test.mjs`): docx4j's `LinkTargetsTest.characterReferencesDecodedAsACommonMarkRendererDecodesThem` and
`MarkdownHostileLinksTest.noEntityEncodedScriptSchemeDestination`, its document's seven new targets among the hostile
ones and its `benignLinksKept` cases. Reported to docx4j the same day; docx4j-25 confirmed and fixed it there.


## 22. Embedded objects: the object block's fields, the embedded-object filter, and warnings naming the part (docx4j CR-070's hand-off, proposed 2026-10-31)

From docx4j-12's hand-off of docx4j CR-070 (`1560ab379`, `VERSION_17_3_5`, unpushed; WD 0.47 draft, REQ-512, REQ-522,
REQ-513, REQ-801; docx4j's `EmbeddedObjectsTest`, 9, the tests to mirror; docx4j is the oracle). Registered as
`core-ts/CR-012.22`, depending on `docx4j/CR-070`, which waits on the portfolio's WD work. Nothing implemented; waits for
Jason's go. Three additions and one consequence for the suite:

1. **REQ-512's object block gains fields**, each absent where it doesn't apply: `kind` (`embed`, `link` from
   `o:OLEObject/@Type`, or `control` for a `w:control`, or an `o:OLEObject` whose part's content type is
   `application/vnd.ms-office.activeX+xml` or `application/vnd.ms-office.activeX`); `relationshipId` (the `r:id`); `part`
   (the embedded part's or control's part name; absent for a link, even with an internal relationship, and for an
   unresolved relationship); `contentType` (the part's); for an OLE 1.0 package (ProgID `Package`, an `Ole10Native`
   stream) `label`, `fileName`, `command` from `Ole10Native`'s plain fields, not the UTF-16 ones, empty absent. A
   `w:control` has no `progId`. docx4j: `TextRun.getObject()` giving a `TextObject`.
2. **REQ-522, an embedded-object filter under `embedded: true`**: asked once per object the extractor would read (an
   embedded OOXML package, an OLE 1.0 package; never a link or a control, never one level down), before reading, with
   the object's description and its address (`body/3/object:0`). Indices count declined objects too, so addresses don't
   move. A decline keeps the object block. A filter that throws declines, with `content.not_read` naming the object's
   part at the anchoring paragraph's address. No filter reads every object.
3. **`altchunk.not_expanded`'s selector is the chunk's part name** (it was the content type, which the warning still
   carries as `contentType`), and a warning raised inside an embedded package or a chunk names the outer package's or
   chunk's part (REQ-801's `content.not_read` rule, applied to every part-naming warning): case 47's nested HTML chunk
   names `/word/chunk47.docx`.
4. **The conformance table**: `phase0/expected-findings.tsv`'s 12 `altchunk.not_expanded` rows are keyed by part name
   (`/word/afchunk.htm`, `/word/chunk43.txt` ... `/word/chunk63.htm`); case 36's count-2 row is split into
   `/word/afchunk.htm` (html reader absent, 1) and `/word/chunk47.docx` (default, 1). `GOLDENS.md`'s selector sentence
   changed with it.

### 22.1 Here today

`embedded: true` is refused (`TextOptionError`, REQ-512, phase 5d), so items 1 and 2 have nothing to change yet: the
object block is written without those fields, and no object is read. `altchunk.not_expanded` is raised by the
`Extractor` with the chunk's content type as its `selector` (`TextWarning.contentType`, section 15), and the suite copied
at docx4j `198d015a3` (`test/text-extraction/manifest.json`) keys its 12 rows by content type; the adapter
(`test/text-extraction/adapter.mjs`) matches a row by `kind` and `selector`, so the next suite copy fails those rows until
item 3 is in (the suite rule: a claimed row that fails, or a count that moves, fails the test). Nothing here is nested
yet (no chunk expanded, no package read), so the outer-part rule of item 3 has no case until 5d and 5e, but the
re-keyed table already shows it: WD 0.47 (draft) states in REQ-801 that a warning raised one level down names the host
package's part (a nested chunk's `altchunk.not_expanded`, a nested `image.not_described`), which is why case 36's row splits
into `/word/afchunk.htm` and `/word/chunk47.docx` (the portfolio session, 2026-10-31). Here, where `/word/chunk47.docx` is
not expanded, its own `altchunk.not_expanded` has that selector, so the split row is met by 22.2 (a) alone; once 5e expands
a `.docx` chunk, the nested HTML chunk's warning must still name `/word/chunk47.docx`.

### 22.2 Proposal

- **22.2 (a), with the next suite copy** (`scripts/copy-text-extraction-suite.mjs` at a docx4j commit holding CR-070's
  table): `altchunk.not_expanded`'s `selector` becomes the chunk's part name (resolved from the `altChunk`'s `r:id` through
  the story part's relationships; the content type kept as `contentType`), the adapter unchanged; the text goldens
  (phase 6) hold no warnings, so none moves. Small: the warning's constructor and the Extractor's one call. The two
  land in one commit, since the pinned rows are the test of it.
- **22.2 (b), with phase 5d** (`embedded`, REQ-512): the object block's fields of item 1 read from the `o:OLEObject`, its
  relationship and part (`Ole10Native` parsed for the three plain fields); the filter of item 2 as a `TextOptions` member
  (`embeddedFilter?: (object: { description, address, part, contentType, kind }) => boolean`, named by the WD when 0.47 is
  ruled); the outer-part rule for every warning raised inside an embedded package or a chunk (5d and 5e alike).
- **Tests**: docx4j's `EmbeddedObjectsTest` mirrored over the suite's fixtures; the conformance suite's rows after the
  copy.

### 22.3 Decisions (for Jason)

| # | Decision | Recommendation |
|---|---|---|
| D1 | When 22.2 (a) lands | With the next suite copy, whenever that is asked for (it needs a docx4j commit holding CR-070's table, which waits on WD 0.47); not before, since the pinned rows would then fail |

22.2 (a) landed with section 24's suite copy, at the 17.3.5 release, on 2026-11-03 (section 24.7): the 12 re-keyed rows pass.
| D2 | Where items 1 and 2 land | Phase 5d, unchanged in scope; this section is their specification when 5d is scheduled |
| D3 | The filter's shape | A function member of `TextOptions`, the WD's name once 0.47 is ruled; a throwing filter declines with `content.not_read`, as docx4j's |

## 23. WD 0.41 to 0.47 statements recorded for the text model (2026-10-31; nothing built)

The portfolio committed WD 0.34 to 0.42 at `e49964f` (2026-10-29), 0.45 at `3693c44` (2026-10-31) and 0.46 and 0.47 at
`fb26239` (2026-10-31). What they say to this package, each recorded here as the portfolio asked, and built only at Jason's
go. Section 22 is 0.47's REQ-512, REQ-522, REQ-513 and REQ-801. The rest:

### 23.1 REQ-1002, `profile` (WD 0.41; docx4j `bc842ac66`, CR-046 section 9, `TextOptionsProfileTest`)

A preset of option values applied before the caller's own, so a caller's option overrides it whichever came first. docx4j's
shape: every option set by name is recorded (each setter and `set(name, value)`), and `profile` fills only the others, so
the order of `profile` and a caller's option does not matter; `profile: word-text`, case-insensitive, hyphen or underscore,
in a map in either order; `toMap` carries `profile` last (null where none); an unknown profile refused naming REQ-1002.
`word-text` = `view` accepted; `include` headers, footers, comments; `comments`, `hidden`, `notes`, `note_references`,
`toc`, `placeholders`, `altchunks` true; `text_boxes`, `list_labels`, `field_codes`, `page_markers`, `alt_text`,
`metadata`, `charts`, `smartart`, `embedded` false; `fields` cached; `bindings` bound; `symbols` asis; `tables` tsv;
`layout` none; `math` unicodemath (the WD; docx4j writes latex, having no UnicodeMath, documented there). An
implementation documents what it does not reproduce: the notes' and comments' forms, CRLF and CR cells, folded hyphens,
Word's linear math, and the three accidents left out (the DATE/TIME/SAVEDATE-triggered open-time update, the SYMBOL
omission, the stale PAGE). Here: `TextOptions` (section 4.4) takes its options by the WD's names; the preset is a table and
the recording of set names. D1 below.

### 23.2 REQ-711, output encoding (WD 0.45)

Wherever an implementation writes a serialization as bytes: UTF-8 without a byte order mark unless the caller names an
encoding; a character the named encoding lacks written as a documented replacement and reported once by
`text.unencodable` (REQ-801) with the count and the first address. A JS string has no encoding under it. Here the text
model, the plain text and the Markdown return strings, there is no CLI and no text file writer, so nothing changes; a
future writer writes `'utf8'` (Node adds no BOM).

### 23.3 Fields under `fields: cached` (WD 0.42, D34; the hidden-code rule; REQ-902's kinds)

Under `fields: cached` a `LISTNUM`, `AUTONUM`, `AUTONUMLGL` or `AUTONUMOUT` gives no text (Word never stores their results
and Word's plain text omits them, as it omits list labels), stays in the block model with a null result and raises no
`field.no_result`; a `SYMBOL` gives its character in every mode (a Windows-1252 code, a symbol font's glyph as its
private-use character, `\u` a code point, `###` for a code Word cannot read), a named departure from Word's converter;
under `update` all five are computed (phase 5a). The code of a field is evaluated without its hidden runs (a `w:vanish`
instruction run is not part of it; an IF whose true branch is hidden gives an empty result), measured on docx4j's
fields-fun memo; this package's `field_codes` reading already leaves a hidden run out unless `hidden: true` asks for the
whole code. Two REQ-902 inspector kinds, info group, anchored at the field: `fields.auto_update` on a `DATE`, `TIME` or
`SAVEDATE` field (Word's open refreshes it and recomputes the document's IF fields with literal or auto-updating operands,
the last field excepted, writing the results on save) and `fields.print_update` on a `PAGE`, `NUMPAGES`, `SECTION`,
`SECTIONPAGES`, `PRINTDATE`, `REF` or `SEQ` field (Word's PDF export updates it, then the literal IFs). This package has
no inspector; the kinds go to whichever CR carries REQ-902. The IF-field probe and the memo (docx4j `fields/cr067-iffield`,
`fields/cr067-fields-fun`) read here on 2026-10-29: the text model the stored result in every case (the paper's section
7.12); the Office JS readers read a nested field's stored result as text too (`NopeTITLE_MISMATCH`), unmeasured against
Word's own `paragraph.text`, which the portfolio proposed Jason measure.

### 23.4 REQ-205, offsets (WD 0.46)

Every count, offset or length into text that the specification states or an implementation returns counts Unicode scalar
values (code points), never UTF-16 code units or bytes; a UTF-16 implementation converts. An emulated API's own offsets
(REQ-202) keep that API's unit, Office JS's being code units, and are not offsets of the specification. Here: `officeOffset`
and `Range`'s and `search`'s offsets stay code units (CR-002 section 13; REQ-202); a WD find or outline offset, when one
is exposed, converts to code points. The text goldens hold astral text (eight files: U+1F600, U+F0041, U+E0041, U+E0042)
but no offsets, so none moves. WD 0.48 (`fb3cfcb`, 2026-10-31; Jason's ruling) carries REQ-205 into REQ-605: a grid table's
column width is the code-point count of its widest cell line (the unit the text's, not an encoding's; a code point is not a
grapheme). Here `tables: grid` pads by string length, UTF-16 code units (`PlainText.mts`'s grid writer: the widths from
`l.length`, the padding `w - text.length`), as docx4j's `PlainText` did; it changes to a code-point count (`[...l].length`,
or a counted iteration) when this section is taken; docx4j and python are changing theirs together. No suite row or golden
holds a grid table with astral text, so none moves; a test with one is added with the change.

### 23.5 REQ-702, the date under `markup_detail: author_date` (WD 0.46; REQ-706's `revision.date` the same form)

The date is the author's local time from `w:date` in ISO 8601 extended format with no designator, the UTC offset appended
where `dateUtc` is present (`w:date` less `dateUtc`: `2026-10-31T11:00:00+11:00`), `dateUtc` alone with a `Z`, the stored
`Z` never written, no conversion; comments the same. **Here today** `TextRevision.date` and `TextComment.date` are the
stored `w:date` string as the package wrote it (`calendarText`, section 15), with its `Z`, which `PlainText` and the
Markdown's CriticMarkup write under `author_date`. So REQ-702 is a behaviour change here: the string is to be formed from
`w:date` and `dateUtc` as stated, in the Extractor's `revisionOf` and the comment reader, and the block model's `date`
documented as the WD's form. D2 below.

**The oracle landed in docx4j** (2026-10-31, `VERSION_17_3_5`, unpushed; the portfolio session): `1a0b5315c` the grid width
(23.4; `gridWidthsCountCodePoints`: `abcd` against `x` and two U+1F600 gives width 4) and `fc71f12e6` the date form, after
Jason ruled the date review's option (c) ("rule (c), yes, build it into 17.3.5"; the date doc's section 3.7, `a6bd4bb`):
`RevisionDates` (localTime, offset, text); `TrackedChange.getAuthorLocalTime()` and `getAuthorOffset()` beside `getDate()`,
the instant, unchanged; `TextRevision` and `TextComment` `getDate()` in REQ-702's form; a comment's `w16cex:dateUtc` found
through its last paragraph's `w14:paraId`, `commentsIds`' `durableId` and `commentsExtensible`; `author: ` alone where there is
no date. WD 0.49 (`a993e46`) adds three precision rules: a zero offset is `+00:00`, never `Z`; an offset is written only
where `w:date` less `dateUtc` is a whole number of quarter hours within -12:00 to +14:00, else none; `w:date`'s designator is
never read, `dateUtc`'s applied, a date-only value is midnight, fractional seconds dropped. The oracle file is
`revisions/cr068/manual-redline-dates.docx`: D1 `2026-10-31T00:00:00`, D2 `2026-10-31T00:00:00Z`, D3
`2026-10-31T00:00:00+00:00`, D4 `2026-10-31T11:00:00+11:00`. Here, when this section is taken: `tracking.mts` gains an
author-local-time and offset reading beside `revisionDateOf` (the instant, unchanged; `TrackedChange.date` and
`Comment.creationDate` keep CR-018's reading), the comment reader follows the `commentsExtensible` path for `dateUtc`
(`parts/wml/comments.mts` already resolves `w16cex` for writes), and `calendarText` gives way to the formed string.

### 23.6 Decisions (for Jason)

Jason, 2026-11-04: "Section 23.6 D1, the preset's math value confirmed" (as built: `latex`, below) and "Section 23.6 D2, the
23.5 date form lands now, for 0.7.0" (section 23.7). D3 is open.

| # | Decision | Recommendation |
|---|---|---|
| D1 | `profile` and its `math` value | Build 23.1 as its own small item when asked (the preset, the recording of set names, `profile` last in `toMap`, the refusal); `math: unicodemath` as the WD says, since this package's `math` option has the value (section 4.4), docx4j's latex a documented difference there, not here |
| D2 | When 23.5 lands | With the next text-extraction suite copy whose rows show the form (docx4j builds it first, as the oracle), or at Jason's go before that; the change is confined to `revisionOf` and the comment reader |
| D3 | 23.3's cached rule for the five fields | With phase 5a, where the five are otherwise computed; a struck-out `LISTNUM` with a stored result in a non-Word file is the one case the rule changes today, not worth a release of its own |

23.1 was built with section 24 on 2026-11-03 (section 24.6's D2; section 24.7). Its `math` value is `latex`, as docx4j's
preset has it, not D1's `unicodemath`: `math: unicodemath` is refused here, so a preset holding it would refuse every
reading. 23.5 is not built; the recut text goldens hold its form, and `text-parity.test.mjs` masks it until it lands.

WD 0.75 (portfolio `682aba9`) corrected the preset's `list_labels` to true. Word's Save As plain text writes list labels;
0.41 had taken `false` from Office JS's `Range.Text`, which leaves them out. WD 0.79 measured what follows a label: the
page draws the level's `w:suff`, and the text save writes one space after every label whatever the suffix. The WD keeps
the page's form, and a comparison with Word's save splits at a tab and a space alike.

Built 2026-11-04 (Jason: "change the list_labels preset"):
- `WORD_TEXT_PROFILE` has `list_labels: true`.
- Its doc comment lists the one space after a label among what the preset does not reproduce, since the level's suffix is
  written here.
- `text-caps.test.mjs`'s preset test asserts the new value.

This departs from docx4j until docx4j follows: its `TextOptions.WORD_TEXT_VALUES` still has `list_labels` false
(`VERSION_17_3_6` at `4f7128174`). Nothing committed moves. The suite's 22 Word text saves pass under the preset, but none
of them holds a numbered paragraph.

### 23.7 REQ-702's date form, implemented (2026-11-04)

Jason, 2026-11-04: "Section 23.6 D2, the 23.5 date form lands now, for 0.7.0". Built as 23.5 says, a port of docx4j's
`RevisionDates` (`fc71f12e6`, released in 17.3.5).

- **`tracking.mts`** gains three functions beside `revisionDateOf`, the instant, which is unchanged:
  - `authorLocalTime(date)`: `w:date`'s fields as written, in ISO 8601's extended form, any designator not read, a date
    alone midnight, fractions of a second dropped;
  - `authorOffsetMinutes(date, dateUtc)`: `w:date` less `dateUtc` (`dateUtc` unzoned is UTC, else moved by its offset),
    only where it is a whole number of quarter hours from -12:00 to +14:00;
  - `revisionDateText(date, dateUtc)`: the local time with the offset after it (`+11:00`; `+00:00`, never `Z`), `dateUtc`
    with `Z` where there is no `w:date`, undefined where there is neither.

  Each takes an `XmlCalendar` or its lexical form. `TrackedChange.date` and `Comment.creationDate` keep CR-018's reading.
- **The text model.** `TextRevision.date` is `revisionDateText(w:date, w16du:dateUtc)`. `TextComment.date` takes its
  `dateUtc` from the comments extensible part, through the comments ids part's durable id for the comment's last paragraph
  (`PackageTrees.commentDatesUtc`, both parts read privately and passed over silently where they cannot be read, as
  section 28's D3 (a) leaves them).
- **The writers.** Under `markup_detail: author_date`, a mark with no date writes its author alone (`{++A: new++}`), where
  it wrote `A, : `. This applies in `PlainText` and the Markdown alike, as docx4j's do.
- **The parity test.** `text-parity.test.mjs` loses its date mask and the `dateFromUtc` entry it set aside
  (`manual-redline-dates`' D2, a mark with only `w16du:dateUtc`). All 338 text goldens equal docx4j 17.3.5's with nothing
  masked for dates: the 204 readings of 112 documents that differed only in the form now agree.
- **Tests** (`text-model.test.mjs`):
  - the probe's `author_date` marker and its `TextRevision.date` take docx4j `TextsTest`'s strings
    (`2026-10-17T00:00:00`, no `Z`);
  - a new test holds the three functions to `RevisionDates`' rules (the quarter hours, the range, `+00:00`, a moved
    `dateUtc`, the designator not read, a date alone, the fractions, a lexical stamp);
  - docx4j's oracle file `revisions/cr068/manual-redline-dates.docx` gives D1 to D4 in its four forms;
  - a dateless mark writes its author alone.

npm run typecheck passes, and npm test passes 1,786 of 1,786.

## 24. `w:caps` in capitals by the run's language: docx4j CR-069 phase 1's hand-off (proposed 2026-10-31)

From docx4j-12's hand-off of docx4j CR-069 phase 1 (`75b9bdb54`, `VERSION_17_3_5`, unpushed; its section 11; `c832243f9`
and `079de83db` after it), on WD 0.50 to 0.52 (REQ-607 and REQ-710's note-reference sentence; portfolio `4b1590d`, `12f9bda`,
`e561572`). docx4j's `CaseMappingTest` (10) is the test to mirror, and the suite's `dpp/` folder (WD 0.50's sixth `[PROBE]`
fixture, Word 365's text saves as the oracle) its conformance rows. D1 to D5 decided 2026-11-02, all as recommended
(section 24.6); D6 the same day, by Jason. **Implemented 2026-11-03** (Jason: "do CR-012 section 24 (capitals)"), all four
phases with the suite copy at the 17.3.5 release, section 22.2 (a), section 23.1's `profile` and the goldens recut
(section 24.7). Phase 2's
hand-off (the drop-cap join) followed the same day, section 24.3, and phase 3's (`<sup>` and `<sub>` in Markdown) on
2026-11-01, section 24.4; phase 4's (`text.formatting_join`, the inspector's, and `strike` taking `w:dstrike`) the same
day, section 24.5.

1. **Three run flags and a language on the block model.** `TextRun` gains `caps`, `smallCaps` and `verticalAlignment`
   (`'BASELINE' | 'SUPERSCRIPT' | 'SUBSCRIPT'`, docx4j's `VerticalAlignment` names as strings, REQ-710's flag), each
   the run's own property, else its styles' (the resolver's effective run properties, which XOR the toggles through
   the style chain), in `Extractor.formatOf` beside `bold`. Unlike `bold`, the paragraph style does not cancel the
   case: a heading style's caps is the text's (WD 0.51; Word's saves have not measured a style's caps, on CR-069's
   list). A run under both is a caps run, `smallCaps` false. A note reference run is baseline whatever its style
   raises (REQ-710: a reference, not a superscript), which holds by construction, since the formatting is set on text
   runs only. And `language` (docx4j `TextRun.getLanguage()`, the WD's `lang`), on a cased run only, so that a
   `w:lang` alone never splits runs: the run's `w:lang/@w:val`, else its styles' with the document defaults' (one
   effective `w:rPr`), else the settings' `w:themeFontLang/@w:val`, else `en-US` (docx4j's documented default). Runs
   merge only where the four agree (`sameFormat`, `copyFormat`).
2. **`CaseMapping`** (docx4j's public class, `src/model/text/CaseMapping.mts`, exported from `./model`): `upper(text,
   language)`, each code point to its Unicode simple uppercase mapping (`UnicodeData.txt` field 12; Java's
   `Character.toUpperCase(int)`), and `i` to U+0130 where the language's primary subtag is `tr` or `az`. Nothing
   expands (`ß` and U+FB01 stay; U+01C6 gives U+01C4, not the titlecase U+01C5), and the UTF-16 length is kept (a code
   point whose mapping would change it is kept, docx4j's guard, its section 11.2 item 3). The block model keeps the
   stored text, so addresses, offsets and `officeOffset` never move.
3. **The writers**: `PlainText` and `WmlToMarkdown` write a caps run, and a small-caps run under `small_caps: upper`,
   through it: a text run, a code paragraph in Markdown, and a comment's text (docx4j `CaseMapping.written`); a field
   code under `field_codes: true` and a list label as stored (both on CR-069's unmeasured list).
4. **The option** `small_caps` (`'asis' | 'upper'`, default `asis`; `TextOptions.smallCaps`), after `symbols` in
   `TEXT_OPTION_NAMES` (WD section 10's order), in `toMap` and by name; the `word-text` preset sets `upper`.

### 24.1 Why a table, not the runtime's uppercase

JavaScript has no simple case mapping: `toUpperCase()` is the full mapping (`ß` to `SS`, U+FB01 to `FI`), and
`toLocaleUpperCase('tr')` gives the dotted capital but still expands `ß`. Taking `c.toUpperCase()` where it is one code
point and `c` otherwise is not the simple mapping either. Measured here (2026-10-31) over every code point, against
Java 21's `Character.toUpperCase(int)` (1,450 code points mapped; Unicode 15.0): Node 22.23 and 24.15 (ICU's Unicode
17.0) differ at 82, 27 where the full mapping expands but a simple one exists (the Greek forms with ypogegrammeni,
U+1F80 to U+1FAF's lowercase, U+1FB3, U+1FC3, U+1FF3: U+1FB3's simple uppercase is U+1FBC, its full `ΑΙ`) and 55
pairs Unicode 16.0 and 17.0 added (U+019B, U+0264, U+1C8A, U+A7CD to U+A7DB, Garay's U+10D70 to U+10D85). Node 18's ICU
is older again, so the runtime's answer would differ across CI's Node 18, 20 and 22. WD 0.52 settles the version: the
simple mapping in the version the implementation documents, a later pair unmapped until it moves; docx4j's is the
running JDK's, 15.0 on the tests' JDK 21, and its rows map only characters stable since 10.0 (`c832243f9`). So here a
generated table at a stated version: `scripts/generate-case-mapping.mjs` reads `UnicodeData.txt` of that version and
writes `src/model/text/caseMapping.generated.mts` (committed, as the font tables are), 1,450 entries in 195 runs of one
delta (stride 1 or 2) at 15.0. No mapping in 15.0 changes a code point's UTF-16 length, so the length guard is a
check, not a case.

### 24.2 The suite and the goldens

- **The suite copy.** `dpp/` comes with the next copy of docx4j's suite (`scripts/copy-text-extraction-suite.mjs`; the
  copy replaces `suite/` whole). That copy is large on its own: docx4j's suite has moved 144 files since `198d015a3`
  (phase 0's tables, CR-068's `revisions/cr068/`, CR-070's re-keyed `altchunk.not_expanded` rows, which section 22.2 (a)
  must land with, and the runner's changes), so it is a recount in its own right. `conformance.mjs` takes docx4j's
  phase 0 changes (`993e385e7`): the `dpp/` folder's four tables, the scenarios `small_caps`, `drop_caps` and
  `profile`, and `word-saves.tsv` read as REQ-1002's NOTE reads a Word save (decoded by its byte order mark, else the
  row's code page, `windows-1252`; the extraction passed through that code page, a character it lacks `?` on both
  sides, which needs a small encoder, `TextDecoder` decoding only; lines compared at CR LF, CR, LF and tab).
  `adapter.mjs` advertises REQ-607. At the 17.3.5 release phase 0 has 82 cases, 30 of them additions to Appendix A, so
  the suite test's pinned 67 and 15 become 82 and 30. docx4j `02f9fc333` (`VERSION_17_3_6`, unpushed on 2026-11-02;
  docx4j-12's note) adds rows only: a fixture, `phase0/extraction-probe-opaque.docx`, with cases 83 to 85 (a PDF in an
  OLE 1.0 package, a PDF in an Acrobat storage, a picture whose only text is drawn), each expecting no token, under
  `embedded: true` (83, 84: REQ-512 opens only a `.txt` package; refused here, section 22, so pending) and `alt_text: true`
  (85, REQ-514), and inspection rows for the inspector. A copy at or after it counts 85 and 33, and changes nothing
  else here; D1 copies at the release, and the next copy after that takes the three.
- **`profile` (section 23.1) is needed for Word's saves.** Every `word-saves.tsv` row is under `profile: word-text` and
  cites REQ-1002, which this package does not advertise, so without 23.1 those 22 rows (16 of them REQ-607's) stay
  pending here and only the token rows check the mapping. D2 below.
- **The text goldens** (phase 6, `test/golden/text/`, this repository's `TextHarness`) gain the four members when the
  harness writes them (its version raised) and are recut from a docx4j build holding `75b9bdb54`. Their plain text moves
  where a text run reads as caps: 30 documents under `test/fixtures/` and `test/text-extraction/` hold `w:caps` or `w:smallCaps` in some part (most in styles:
  checks 22, 24 to 26, `loadAndSave.docx`, the `parity/` tables), so how many readings move is known at the recut.
  docx4j's own suite has no block-model golden to recut (WD 0.52's correction).
- **Tests**: `CaseMappingTest` mirrored (Word's table; the tr/az rule; the differences from `toUpperCase` pinned, `ß`,
  U+FB01, U+1FB3, the titlecase digraph, a supplementary letter; the length kept for every code point; the flags and
  the language on Word's probe; a paragraph style's caps; a run under both; runs merged by language; the language of
  last resort; a note reference baseline; the option), and the generated table held to its version's file.

### 24.3 Phase 2's hand-off: the drop cap joined to its word (docx4j `15c66769f`, WD REQ-521)

From docx4j-12 the same day (docx4j CR-069 section 12; `DropCapJoinTest`, 8, to mirror; WD 0.54, portfolio `e1332e6`,
writes docx4j's shapes into REQ-521 and the warning's selector into REQ-521 and REQ-801), to land with the rest of
section 24, since the same suite copy carries its rows (six `paragraph.drop_cap_joined` rows over the three views, and
Word's `bisect/C02.txt` under `profile: word-text`).

1. **A frame**: one `w:p` whose effective `w:framePr/@w:dropCap` (its own or its paragraph style's) is `drop` or
   `margin`, whose text as read in the view holds no whitespace and no space character (U+00A0 included; an empty
   frame, a picture's drop cap, counts as one word at most), which carries no `w:sectPr` (docx4j leaves a frame that
   ends a section as it is; WD 0.54, portfolio `e1332e6`, states it in REQ-521) and which no deleted mark has joined already.
2. **Read, then taken.** The frame is read as a paragraph of its own (its fields, bookmarks and notes in reading
   order), then the next sibling in the same container takes it, if that sibling is a paragraph, passing over markers
   only (bookmarks, range starts and ends, `w:permStart`/`w:permEnd`, `w:proofErr`) and what the view removes. Anything
   else next (a table, a block-level control, an `altChunk`, the end of the body, a cell, a note or a text box) leaves
   the frame as it is. Every story and every cell is in scope.
3. **The join**: the frame's runs and fields at the start of the second paragraph's block, no separator; the block keeps
   the second paragraph's address and properties (style, alignment, numbering), the frame's dropped. The letter's run
   merges into the word's first run where the block model's formatting agrees (with section 24's four members among
   it), as runs merge throughout: Word's C02 gives one run, `The C02_ modern ...`; a bold or a cased letter stays its
   own run. The joined block takes the frame's place in the block list, so what the frame anchored (a text box) still
   follows the joined paragraph (REQ-518). **Here too the letter merges, as docx4j's `joinDropCap` merges it** (D6,
   decided by Jason 2026-11-02, reversing the recommendation that it stay its own run): at this one join the runs merge
   on docx4j's rule (the same kind, hidden and placeholder flags, revision and formatting), which replaces section 4.4's
   `officeOffset` contiguity rule there, since the frame is a paragraph of its own in Office JS and the two runs' text
   comes from two paragraphs' `Paragraph.text`. The merged run keeps the letter's source, and its `officeOffset` is
   undefined, no single offset describing it (a run with no offset claims none, so section 4.4's invariant holds); a
   bold or a cased letter, its formatting different, stays its own run with its offset. docx4j-python's CR-029 section
   4.5 (`120c316`) writes the same rule, so the block models agree with docx4j's run for run.
4. **No block, no join.** Where the paragraph next makes no block (wholly hidden under `hidden: false`, a table of
   contents' under `toc: false`), the frame stays a paragraph. A frame whose mark the view deletes is already one
   paragraph with the next (CR-043's join, at the first paragraph's address): no drop-cap join and no warning.
5. **The warning** `paragraph.drop_cap_joined` (REQ-801) at the frame's address, its selector the name of the part the
   paragraphs are in (`/word/document.xml`), as the `dpp/` rows have it.
6. **The option** `drop_caps` (`'join' | 'asis'`, default `join`; `TextOptions.dropCaps`), after `toc` in
   `TEXT_OPTION_NAMES`; the `word-text` preset sets `asis` (Word's text save writes `T`, then `he C02_ ...`).
   `adapter.mjs` advertises REQ-521.

Here: `Extractor.blocks` (where the deleted-mark chains are built, section 15) remembers a frame just read, and
`paragraph` returns its block, as docx4j's now does, so the next one can take it. docx4j's eighth item, the
inspector's record of the frame's `w:p` at the joined block's address, has no counterpart: this package has no
inspector. No document under `test/fixtures/` or `test/text-extraction/` holds a `w:dropCap` of `drop` or `margin`, so no
text golden moves for the join; only the `dpp/` probe and its bisect files have one.

### 24.4 Phase 3's hand-off: `<sup>` and `<sub>` in Markdown (docx4j `5a2ce31ee`, WD REQ-710)

From docx4j-12 on 2026-11-01 (docx4j CR-069 section 13; docx4j-markdown's `MarkdownVerticalAlignTest`, 6, to mirror),
landing with the rest of section 24: the same suite copy carries its rows (`H<sub>2</sub>O`, `x<sup>2</sup>`,
`1<sup>st</sup>` and `48,210<sup>3</sup>` under Markdown, `48,2103` in plain text, Word's `bisect/C06` and `C07` saves under
`profile: word-text`, and both hand-cut goldens, `dpp-forks-word365.accepted.txt` and `.md`). At `5a2ce31ee` docx4j's
`dpp/` run is 188 passed, 4 pending (phase 4's `text.formatting_join`, a capability of the inspector, which this
package has no counterpart to), and all 22 of Word's saves agree.

1. **`WmlToMarkdown`**: a text run whose `verticalAlignment` is `SUPERSCRIPT` or `SUBSCRIPT` is written between `<sup>`
   and `</sup>`, or `<sub>` and `</sub>`, as `MdHtmlInline` nodes (which `commonmark.mts` already renders, for `<br>` and
   CriticMarkup), never as text and never as a Unicode superscript. Plain text is unchanged: the baseline characters.
2. **Outside the emphasis**: `48,210<sup>**3**</sup>`, `<sub>~~*x*~~</sub>`; in `48,210**<sup>3</sup>**` the `**` is not
   left-flanking (a digit before it, `<` after it), so it would not open. The inline sink keeps the alignment beside the
   emphasis flags, so adjacent runs share one pair of tags where bold, italic, strike and the alignment agree (the
   emphasis flush rule): `x<sup>ab</sup><sup>**c**</sup><sub>d</sub>`.
3. **Code**: a monospace run is a code span inside the tags (``<sup>`f()`</sup>``); a code block gets no tags, its text
   literal, so a raised run there is its baseline characters.
4. **Line breaks** split a run, and each line is wrapped on its own.
5. **A note reference** is a reference run, never a text run, so never wrapped (`Body[^1]`, even under a direct
   `w:vertAlign` on its run); this holds by construction, as in section 24 item 1.
6. **Document text cannot form the tags**: the renderer escapes its `<`, so a `<sup>` typed in the document shows as text.
7. `adapter.mjs` advertises REQ-710.

docx4j's `Docx4J.toHTML` writing `sup` and `sub` elements (its D4) is its own converter, not the WD's, and this package
writes no HTML: nothing to port. WD 0.55 (portfolio `2adc557`) states items 2, 3 and 5 in REQ-710, from docx4j's
points: the tags enclose the run's emphasis and a code span, a fenced code block's run is on the baseline, a note reference
is never wrapped, the NOTE giving the flanking reason; no conformance row covers the nesting yet, so here it is held by
`MarkdownVerticalAlignTest` mirrored, with docx4j's strings. Here 11 documents under `test/` have a raised or lowered run in their main part; their
Markdown gains the tags, which no committed golden holds (the phase 6 goldens are the block model and plain text;
section 16.5's sweep was not committed), and docx4j changed none of the Markdown tests `markdown.test.mjs` mirrors.

### 24.5 Phase 4's hand-off: `text.formatting_join`, and `strike` taking `w:dstrike` (docx4j `7326296b1`)

From docx4j-12 on 2026-11-01 (docx4j CR-069 section 14). The kind itself is the inspector's (`InspectWalk`, REQ-905's
group by format; `INSPECTION.md`'s row and `support/inspect_oracle.py` in the suite), and this package has no inspector,
so there is nothing to build for it here; the `dpp/` suite's four `inspect text.formatting_join` rows (`1.3161.335` and
`48,2103`, on the probe and on `bisect/C04` and `C07`) pend here by capability, whatever the copy. docx4j's `dpp/` run is
now 192 passed, 0 pending.

One change reaches the text model: **`TextRun.strike` takes `w:dstrike` as well as `w:strike`** (struck once or twice,
the run's own else its styles'), and the paragraph style's `w:strike` or `w:dstrike` cancels it, as before, so Markdown
writes `~~` for a double-struck run (WD 0.56, portfolio `1eb5791`, states it in REQ-703's emphasis bullet: the block
model's one strike flag covers both, a paragraph style's either cancelling it). Here it is one line in
`Extractor.formatOf`, with the property's doc comment. No
text golden moves: of the two documents under `test/` holding `w:dstrike`, `parity/NumberingImplicitNumId.docx` has it only
in a style, off, and check 60's file has no text golden.

### 24.6 Decisions (taken 2026-11-02, all as recommended)

Jason, 2026-11-02: "CR-012 section 24, 56 & 26 decisions as recommended" (the 56 read as 25: CR-012 has no section
56, and sections 24 to 26 were the three with decisions open).

| # | Decision | Recommendation |
|---|---|---|
| D1 | When it lands | With the next suite copy, one commit with section 22.2 (a), since the `dpp/` rows and Word's saves are its test and the copy brings CR-070's re-keyed rows too; at the 17.3.5 release (tag `docx4j-17.3.5`, `64fae4cd0`, on Maven Central 2026-11-01), whose suite files are phase 4's (`7326296b1`): nothing the copy reads changed after it (CR-069's phase 5, `c102d2ef6`, and `4a10eed5b`, the HTML markup view's dates, touch none), so the suite is copied once |
| D2 | `profile: word-text` | Take section 23.1 with it (its D1), so that Word's 22 saves are checked here as in docx4j; the preset small (a table and the recording of set names) |
| D3 | The members' names | docx4j's (`caps`, `smallCaps`, `verticalAlignment`, `language`), as every block-model name here, the WD's `lang` noted in the doc comment |
| D4 | The Unicode version | 15.0, the version docx4j's tests run (JDK 21), so that a golden recut from docx4j agrees code point for code point; documented in `CaseMapping`'s doc comment as WD 0.52 asks; moved deliberately, never by the runtime |
| D5 | The goldens | Recut with `TextHarness` writing the four members, from the 17.3.5 release, which holds `75b9bdb54` (`test/java/pom.xml` raised from 17.3.4 to it), in the same change; the parity workflow moved to `VERSION_17_3_6` ahead of it (Jason, 2026-11-02) |

Added after them (2026-11-02, from docx4j-python's CR-029 Q3, through the portfolio session), and decided the same day
by Jason against the recommendation, in the docx4j-python session (relayed by docx4j-python-64): "you and core-ts should
handle a drop-cap letter as docx4j does!"

| # | Decision | Recommendation | Decided |
|---|---|---|---|
| D6 | A joined drop cap's letter in the block model (section 24.3, item 3) | Its own run, as section 4.4's `officeOffset` rule makes it and as docx4j-python's CR-029 Q3 had it: a run's text agrees with `Paragraph.text` within one paragraph, and the frame is its own paragraph in Office JS. A named departure from docx4j's merged run; the plain text, the Markdown and the goldens' joined runs unchanged. The case against: a block-model consumer comparing runs with docx4j's sees one more run | As docx4j: the letter's run merges into its word's first run on docx4j's rule, keeping the letter's source, `officeOffset` undefined; a letter whose formatting differs stays its own run with its offset (section 24.3, item 3; docx4j-python's CR-029 section 4.5, `120c316`) |

### 24.7 Implemented (2026-11-03)

Jason, 2026-11-03: "do CR-012 section 24 (capitals)". Built as sections 24 to 24.5 say, with D1 to D6 as decided, in one
change with the suite copy (D1), section 22.2 (a) (D1), section 23.1 (D2) and the goldens (D5).

- **The text model.** `TextRun` gains `caps`, `smallCaps`, `verticalAlignment` and `language`, set in `Extractor.formatOf`
  beside `bold`; `sameFormat` and `copyFormat` carry them, so a `w:lang` alone never splits runs. `language` is the run's
  `w:lang`, else its styles' with the document defaults' (the resolver's effective `w:rPr`), else `w:themeFontLang`, else
  `en-US`. `strike` takes `w:dstrike` (section 24.5). The drop-cap join is `Extractor.dropCapFrame` and `joinDropCap`:
  the frame's block is held per container walk, `blocks()`'s, and `paragraph` now returns its block. `extractBlocks`
  (section 17.13) reads each block on its own, so it joins no frame. Under D6 the merged run keeps the letter's `source`,
  and its `officeOffset` is undefined; a bold or cased letter keeps its own run, with its offset in its own paragraph.
- **`CaseMapping`** (`src/model/text/CaseMapping.mts`, exported from `./model`): `upper`, `isUpper`, `written` (a run, a
  block or a comment), `DEFAULT_LANGUAGE` and `UNICODE_VERSION`. Its table `caseMapping.generated.mts` comes from
  `scripts/generate-case-mapping.mjs <UnicodeData.txt> 15.0.0`, which takes the file's path (it fetches nothing) and
  records the file's SHA-256; `--check` regenerates and compares. The table has 1,450 code points in 200 runs of one
  delta and one stride (section 24.1's 195 was another compression of the same pairs). It equals Java 21's
  `Character.toUpperCase(int)` at every code point (Java's dump compared, no difference), and no pair is left out by the
  length guard.
- **The writers.** `PlainText` and `WmlToMarkdown` write a text run, a code paragraph's text and a comment's text through
  `CaseMapping.written`. Field codes and list labels are written as stored. `InlineSink` carries the alignment beside
  the emphasis, and the tags go outside it (section 24.4).
- **The options.** `drop_caps` comes after `toc` and `small_caps` after `symbols` in `TEXT_OPTION_NAMES`. `profile` is
  last there, and in `toMap`, where it is `null` with none set. `WORD_TEXT_PROFILE` holds docx4j's values. An unknown
  profile is refused naming REQ-1002. There are two departures:
  - **`math: latex` in the preset.** This is docx4j's value, and not `unicodemath`, which section 23.6's D1 recommendation
    said. That recommendation was wrong: `math: unicodemath` is refused here (`checkImplemented`, as docx4j refuses it),
    so a preset holding it would refuse every reading under `profile`. The preset therefore leaves math as LaTeX, a
    documented difference from the WD's preset, as docx4j's is. **For Jason**, if he wants it otherwise.
  - **What counts as the caller's.** An option set by name (`set`, `TextOptions.of`, `include()`) is the caller's: a
    profile applied before or after leaves it. docx4j's builder methods record their option too. Here the options are
    public members, and a member assigned directly is not recorded, so a profile applied after the assignment
    overrides it. The doc comment of `set` says so.
- **Section 22.2 (a).** `altchunk.not_expanded` carries the chunk's part name, and `TextWarning.selector` reads branch,
  then part name, then content type, as docx4j's `getSelector` does since 17.3.5.

**The suite at the 17.3.5 release** (`64fae4cd0`, 307 files; manifest.json; `test/text-extraction/README.md`):
- **Copied files.** `dpp/`, `bind-props.docx`, CR-068's `revisions/cr068/`, CR-043 section 17's probes, and check 54's and
  57's Word saves under `revisions/core-ts/` are new here. Five revisions fixtures are now listed at their
  `test/fixtures/` copies.
- **The runner.** `conformance.mjs` takes docx4j's changes:
  - CR-069's pending reasons;
  - the inspection table's `capability` column, docx4j CR-050 phase 4, whose `expected-inspection-html-status.tsv` is
    gone;
  - `verifyWordSave`, with a small Windows-1252 encoder, since `TextDecoder` decodes only;
  - the three scenarios.
- **The adapter.** It advertises REQ-1002, REQ-607, REQ-521 and REQ-710. It does not advertise `text.formatting_join`,
  which needs an inspector.
- **`phase0/`.** 1,772 rows: 786 pass, 986 pend.
- **`dpp/`.** 192 rows: 184 pass, among them all 22 of Word's saves. 8 pend: the inspector's 6, and the two
  whole-document goldens under REQ-1203, whose text is still held exact by a test of its own.
- **Against docx4j's own reports.** Both directories give the same rows in the same order as docx4j's own reports
  (`docx4j-core-tests/target/text-extraction/`). docx4j's report at its head has 40 more `phase0` rows, cases 83 to 85
  of `02f9fc333`, which the next copy takes (D1).
- **The agreement test.** 212 fixtures (174 revisions, 38 text-extraction), at no difference.

**The goldens** (D5):
- **The cut.** `TextHarness` is version 2: a run's four members, each where not its default. `test/java/pom.xml` is at
  17.3.5, and the goldens were recut from that release (`docx4jCoreJarSha256` `c196579b75735e62`). There are 338
  committed goldens: the 282, plus `fields/`'s two and the suite copy's 59, less 5 whose documents moved under
  `test/fixtures/`. A hand-run also writes 51 for the Word checks' built files (checks 48 to 72, git-ignored), which
  are not committed, as before.
- **What moved for section 24.** Two documents' plain text moved: `parity/tables-conditions` and its mode-12 copy read
  their first column in capitals. Five carry the members, and both sides agree.
- **What the release brought besides.** 17.3.5's other changes are set aside in `text-parity.test.mjs`. Each must still
  differ, so that its arrival fails the test:
  - **REQ-702's date form** (section 23.5, its D2 open). docx4j writes `w:date`'s wall clock with the offset
    `w16cex:dateUtc` gives, and a dateless mark as its author alone. The mask takes the zone off every date on both
    sides, so the digits are still compared, in 204 readings of 112 of the earlier documents and in the new ones'
    markup readings. `manual-redline-dates.docx`'s D2 is set aside by address: its date comes from `w16du:dateUtc`
    alone, and this package leaves it out.
  - **Nested fields** (phase 5a; docx4j CR-067 D4). Nine blocks of the expression probe and Word's save of it: docx4j's
    block model gives the nested field its stored result and the outer instruction that result as an operand. The text
    agrees.
  - **Equations** (phase 5b). Two of Word's saves of check 57.

  The hand-run over the built check files, compared once and not committed, shows the same three causes (checks 51 and
  57 on equations). It also shows one more, check 72's misplaced children (CR-016 section 7), in 13 of its 18 files:
  JAXB drops a run, a cell or a row in the body and keeps a paragraph in a run; the objects facade keeps the first and
  drops the last. 72e's and 72j's bare breaks are read here as Word reads them (CR-021), which docx4j does from 17.3.6
  (its CR-073), not in the 17.3.5 release.

**Tests:**
- `test/text-caps.test.mjs` (23) mirrors docx4j's `CaseMappingTest`, `DropCapJoinTest` and `TextOptionsProfileTest`, with
  the table, `w:dstrike` and a Word save under the preset.
- `markdown.test.mjs` gains `MarkdownVerticalAlignTest` (6, docx4j's strings; its HTML rendering is commonmark-java's,
  not ported) and the writers' capitals.
- `text-extraction.test.mjs` gains the `dpp/` suite, its goldens, the capability column and `verifyWordSave`.

Not ported: docx4j's memo test under the preset, whose fixture this repository does not hold (a Word save under the
preset stands in), and the inspector's `text.formatting_join`.

### 24.8 WD 0.80: the chain ends at `default_language`, not `w:themeFontLang` (proposed and implemented 2026-11-04)

WD 0.80 (portfolio `df66c75`) rules WD 0.72's open item (1) (Jason: "Strike w:themeFontLang from REQ-607's chain; add
a documented default-language option"). A cased run's language is now:
- the run's `w:lang/@w:val`;
- else its styles';
- else `w:docDefaults`';
- else the new option `default_language`, a BCP 47 tag, `en-US` by default.

`w:themeFontLang` is no longer a link. docx4j measured this on its screen-caps probe in Word 365 on 4 November. A
`w:caps` run with no language anywhere is cased by the installation's editing language, on the screen, in the PDF and in
the text save alike. A file with and without `w:themeFontLang` behaved identically under both an English and a Turkish
editing language. A library has no editing language, so the option stands in for it. The option reaches only this
mapping, and the `word-text` preset leaves it at its default. The settings part is no longer consulted for the caps
language.

**Here today** (section 24.7). `Extractor.language` takes the run's `w:lang`, else its styles' with the document
defaults'. After that it falls to the settings' `w:themeFontLang`, then `CaseMapping.DEFAULT_LANGUAGE` (`en-US`).
`TextOptions` has no `default_language`. docx4j has not built the change yet: `VERSION_17_3_6` at `4f7128174` still reads
`w:themeFontLang` (`Extractor.java` line 2753).

**Measured** (2026-11-04, on the build as section 24.7 left it). Each document was read twice: once as built, and once
with `w:themeFontLang` deleted from the settings tree, which is what the change does here. The reading included every
story, hidden text and comments.
- **This repository's 397 documents** under `test/fixtures/` and `test/text-extraction/` (387 `.docx`, 2 `.docm`, 8 flat
  OPC; the suite's copy among them, part of it not yet committed): every one reads, and nothing moves, neither the text
  nor any cased run's `language`. 248 of them have a `w:themeFontLang` (163 `en-AU`, 81 `en-US`, one each `en-GB`,
  `ru-RU`, `et-EE` and `it-IT`). 21 hold a caps or small-caps run, and none of those runs reaches the last link. So the
  338 text goldens, the suite's rows and Word's 22 text saves are unchanged.
- **docx4j's part-not-read fixture** (`docx4j-core-tests/src/test/resources/text-extraction/part-not-read/`,
  `w:themeFontLang` `tr-TR`, read here in section 28.4). 5 of its 8 files move. Each caps line that falls to the last link
  changes from the dotted to the undotted capital I:
  - **intact and numbering-absent:** both caps lines (`İSTANBUL CAPS-BY-STYLE` and `İSTANBUL DİRECT CAPS` become
    `ISTANBUL CAPS-BY-STYLE` and `ISTANBUL DIRECT CAPS`);
  - **numbering, styles and styles-absent:** the direct line only (here the style-cased run already reads as stored,
    section 28.4's two defects).

  The settings and settings-absent files read `en-US` already. numbering-unneeded holds no caps run. The direct line
  moves too because the direct run (`<w:caps/>`, no `w:lang`) also falls to the last link. WD 0.80's Appendix A.8 row
  names only the style-cased run. docx4j's expected texts have both lines dotted today (`part-not-read-intact.*.txt`),
  and both move with its build.

**Proposed.**
1. **The option.** `TextOptions.defaultLanguage` (`default_language`), a string defaulting to
   `CaseMapping.DEFAULT_LANGUAGE`. It goes into `TEXT_OPTION_NAMES` and `toMap()` after `small_caps`, the WD's options
   order. It is set by name like every other option, kept as the caller spells it (trimmed), and refused with a
   `TextOptionError` (`invalid`, REQ-607) where it is not a well-formed BCP 47 tag (`Intl.getCanonicalLocales` throws a
   `RangeError` on one; D2). It is not in `WORD_TEXT_VALUES`, so the preset leaves it.
2. **The chain.** `Extractor.language` becomes the run's `w:lang`, else its styles' with the document defaults', else
   `options.defaultLanguage`. The `themeFontLang` member goes. The settings tree is no longer read for the caps language.
   `TextRun.language` and `CaseMapping`'s doc comments say so. `CaseMapping.upper(text, undefined)` keeps `en-US`.
3. **Section 28.** The settings part's consults (28, 28.2 item 3 and 28.4) lose the caps language. Its `part.not_read`
   then rests on `fields_update_on_open`, forms protection and even headers, as the WD now has it.
4. **Tests.** `text-caps.test.mjs`'s "language of last resort" test is turned around:
   - `w:themeFontLang` `tr-TR` with no other language reads `ISTANBUL`;
   - `default_language: tr-TR` reads `İSTANBUL`, with `language` `tr-TR` on the run;
   - a run's own `w:lang` `en-US` under `default_language: tr-TR` stays `ISTANBUL`.

   It also tests the option's default, its name in the map, its refusal of a malformed tag, and `profile: word-text`
   leaving it alone. The adapter needs no change: `optionsOf` passes a scenario's `default_language: ...` to `set`.

A suite copy or a part-not-read fixture taken after docx4j builds the change carries the new expected texts. Built as
above, this package reads them as docx4j does.

WD 0.81 (portfolio `29afa65`, 2026-11-04) corrects Appendix A.8 to match the measurement above. The intact text loses the
dot on both cased lines, since neither the style-cased run nor the direct `w:caps` control has a `w:lang`. REQ-607's NOTE
records the measurement and names this section as proposed. D2 is now an open item in the WD for Jason, with this
section's rule recommended for every port: a value that is not well formed under BCP 47's grammar is refused as an
invalid option value, so a typo cannot select `en-US` without anyone noticing. The mapping uses the language subtag only
and ignores the region, which is what `CaseMapping` does already (`tr` and `az`). Once built, this section is
registered as a new entry, `core-ts/CR-012.24.8`, depending on `core-ts/CR-012.24`.

**Implemented (2026-11-04).** Built as proposed, items 1 to 4:
- **The option.** `TextOptions.defaultLanguage` (`default_language`) sits in `TEXT_OPTION_NAMES` and `toMap()` between
  `small_caps` and `math`. It defaults to `CaseMapping.DEFAULT_LANGUAGE`, and is kept as given, trimmed.
- **The check.** `languageTag` refuses a value that RFC 5646's `Language-Tag` grammar (section 2.1) does not produce, with
  `TextOptionError` (`invalid`, REQ-607). The grammar is a langtag, a private-use tag or one of the irregular
  grandfathered tags; a non-string is refused too. It is checked by a regular expression, not by `Intl`:
  `Intl.getCanonicalLocales` takes Unicode's locale identifiers, which refuse some well-formed BCP 47 tags (an extlang
  such as `zh-min-nan`, `i-klingon`, a private-use `x-none`). The grammar admits `turkish` or `english` as a language
  subtag (five to eight letters, a form the IANA registry reserves and holds none of), so such a word maps as `en-US`.
  Refusing it would need validity against the registry, not well-formedness, and WD 0.81's open item asks only for the
  latter.
- **The chain.** `Extractor.language` is the run's `w:lang`, else its styles' with the document defaults', else
  `options.defaultLanguage`. The settings tree is no longer read for it.
- **The doc comments.** `TextRun.language` and `CaseMapping.DEFAULT_LANGUAGE` say the same.
- **The preset.** `WORD_TEXT_PROFILE` does not hold the option, so a caller's value survives `profile: word-text`.
- **Section 28's text** loses the caps language from the settings part's consults.
- **Tests.** `text-caps.test.mjs`'s last-resort test is turned around:
  - with no language anywhere, a caps run reads `ISTANBUL` with and without `w:themeFontLang` `tr-TR`;
  - `default_language: tr-TR` gives `İSTANBUL` and the run's `language` `tr-TR`;
  - a run's own `w:lang` `en-US` stays `IZMIR`;
  - `default_language: az` survives `profile: word-text`.

  A new test covers the option by name: its default, its place in the order, the preset leaving it, a tag kept as given,
  twelve well-formed tags accepted and nineteen values refused.

npm run typecheck passes, and npm test passes 1,779 of 1,779. The text goldens and the suite's counts are unchanged, as
measured.

WD 0.83 (2026-11-04) writes D2 into REQ-607: a value not well formed under BCP 47 is refused as an invalid option value.
It records that the check is for well-formedness, not validity, so `turkish` maps as `en-US`. The portfolio recommends
leaving it there, since only `tr` and `az` change the mapping. Registered as `core-ts/CR-012.24.8`, done (portfolio
`e266b2d`).

| # | Decision | Recommendation | Decided (Jason, 2026-11-04) |
|---|---|---|---|
| D1 | When to build it | On its own, after section 24 is committed as it stands. Section 24 then matches the 17.3.5 release its goldens and suite are cut from, and this change matches docx4j's follow-on (CR-046 section 10). Nothing in this repository moves, so the order costs nothing. | "build it now", after section 24's commit (`46b2ce6`) |
| D2 | A `default_language` that is not a well-formed BCP 47 tag | Refused with `TextOptionError` (`invalid`), as this package refuses every other option value outside its domain. Java's `Locale.forLanguageTag` accepts any string, so docx4j would have to check explicitly. An open item in WD 0.81, this rule recommended for every port. | As recommended |

## 25. A story part that cannot be read: `content.not_read`, docx4j `4fdd80063`'s hand-off (proposed 2026-11-02)

docx4j-12's note of docx4j `4fdd80063` (`VERSION_17_3_6`, unpushed; Jason there: "make those three throw a
Docx4JException naming the part and its cause"; docx4j CR-065 section 9). In docx4j a part that cannot be read loads
with no content (its CR-065 D1), and the text model now says so:
- the main document part: `Texts.of(package)` and `Texts.of(part)` throw, "The content of /word/document.xml could not
  be read, so it cannot be read as text: <the deepest cause>", where the result was empty with no warning;
- an embedded or chunked document's main part: `content.not_read` (REQ-512) instead;
- the footnotes, endnotes, a header, a footer, the comments or the glossary, where the reading takes them: nothing from
  that part and `content.not_read` (REQ-801) naming it, the body still read, where the notes threw a
  `NullPointerException` and the rest were passed over silently.
No expected-tokens row changes. `UnreadablePartTest` (+5) is docx4j's test.

**Here today** (measured 2026-11-02 on `loadAndSave.docx`, each story part's root end tag left unclosed in turn, as
docx4j's test breaks one, read with every story included):
- the main document part: `Texts.of` throws already, the part's own `PartUnmarshalException` ("/word/document.xml:
  Malformed XML (line 2, column 25565): end tag name contains invalid characters: "w:document""), since the part is
  read when asked and is never held empty; `Texts.of(part)` the same;
- the footnotes, the endnotes, each of three headers and three footers, the comments: read, that part's text absent,
  **no warning** (`PackageTrees.read`'s `readQuietly`). The glossary is read the same way;
- an embedded or chunked document: not read here (`embedded: true` is refused until phase 5d; chunks are
  `altchunk.not_expanded` until 5e), so REQ-512's half lands with those phases.

**Proposed.**
1. `PackageTrees.read` keeps the parts it could not read, and the extractor raises `content.not_read` for each where the
   reading takes that story (the notes under `notes`, the default; headers, footers, comments and the glossary when included), with
   `partName` the part's name, the address the story's prefix for a header or footer (`header:rId8`) and none for the
   others, as docx4j's `storyContent`; the body is read as now.
2. The main part: keep throwing the part's `PartUnmarshalException`, which already names the part and the cause, and
   is what every other reader here throws (CR-001 section 26's rule). docx4j's wording is an unchecked wrapper Java
   needs because the text model declares nothing; nothing here declares exceptions (D1).
3. Tests: `text-model.test.mjs` gains docx4j's five as they apply (the package's main part, a part's, a header, the
   notes and headers as `content.not_read`, the embedded case pending with 5d), on `loadAndSave.docx` broken in memory.
   No golden moves: no fixture holds an unreadable part.

| # | Decision | Recommendation |
|---|---|---|
| D1 | The main part's error | The part's `PartUnmarshalException` as it is (its message names the part and the cause), not docx4j's sentence; a caller matching on docx4j's text is the case against, and none is known |
| D2 | When it lands | With section 24's suite copy or on its own; it touches only `TextContext.mts` and the extractor's story reads, and no suite row moves |

**Decided 2026-11-02, D1 and D2 as recommended** (Jason, with sections 24 and 26; his words are in section 24.6). Under
D2 it lands with the suite copy or on its own, whichever comes first.

### 25.1 Implemented (2026-11-02)

Jason: "commit then go for section 26, then section 25"; on its own, before the suite copy (D2). As proposed:
- `PackageTrees.read` keeps each story part it could not read, with the reason (`unreadable`): the footnotes, the
  endnotes, the comments, every header and footer, and the glossary when it is included. The settings, the comments'
  extended part and the document properties are no story, and are read as before.
- The extractor raises `content.not_read`, `partName` the part's name, where the reading takes that story, as docx4j's
  `storyContent`: the notes under `notes` (the default); a header or footer that a section shows, when included, at its
  prefix (`header:rId16`); the comments when included, and in markup; the glossary when included. The story part
  overloads say it too (`Texts.of(footnotesPart)`, `Texts.of(commentsPart)`). Nothing of that part is read; the body as
  before. A header or footer no section shows (a first page's without `w:titlePg`) is not the reading's, and nothing is
  said, as in docx4j.
- D1: the main part's `PartUnmarshalException`, as before. Read alone, a header or footer that cannot be read throws its
  own `PartUnmarshalException` the same way (`Texts.of(headerPart)`), where docx4j throws its unchecked exception naming
  the part; before, it read as empty, silently.
- An embedded or chunked document's main part (REQ-512's half) lands with phases 5d and 5e.

Tests (`text-model.test.mjs`, 4), on `loadAndSave.docx` (and `invoice.docx` for the glossary) broken in memory as
docx4j's `UnreadablePartTest` breaks a part: the main part from the package and from the part; a header read alone and
in the package's reading, the body still read, nothing said when headers aren't asked for; the footnotes, the endnotes,
a footer and the comments, with `notes: false`, the comments outside markup, a footer no section shows and the part
overloads; the glossary included and not. No golden or suite row moves: no fixture holds a part that cannot be read.
1,652 tests pass.

## 26. A SET field's result is never shown (WD 0.37 REQ-505; docx4j `f9992c7eb` and `4b066a369`, proposed 2026-11-02)

docx4j-12's note of docx4j `4b066a369` (`VERSION_17_3_6`, unpushed; CR-067 section 15; `FieldPartAndSimpleSetTest`) made a
`SET` written as `w:fldSimple` show nothing in every mode, "as the complex form already did" (since CR-067 phase 2,
`f9992c7eb`, 2026-10-28). The rule is REQ-505's since WD 0.37: "a field's cached result MUST be emitted ..., except a SET
field's, which MUST NOT be emitted in any mode: Word stores the value as the field's result under a bookmark of the
field's name and displays nothing", measured on docx4j's `fields/cr067-phase2/expr-probe-r1.docx` (case 106,
`S01_SET: { SET total 42 }`, blank in Word's text and PDF). The block model keeps the field, its result `""`, or `null`
with `field.no_result` where it has no result content.

**Here today** this package advertises REQ-505 but shows a `SET`'s stored result, in both forms, under the default
`fields: cached`. Measured 2026-11-02: Word 365's own save of the probe (`expr-probe-r1-word365.docx`, the result `42` stored
inside the `total` bookmark) reads `S01_SET = 42` here, where Word shows `S01_SET = `; a built paragraph with a complex and
a simple `SET` reads `SET_COMPLEX_STORED` and `SET_SIMPLE_STORED`. No suite row holds a `SET` (the probe is in docx4j's
fields tests, not the text-extraction suite), so the conformance run cannot see it. The bookmark keeps its text, so a
`REF total` still reads `42` (case 107), as it does here.

**Proposed.** In the extractor, a field whose instruction's name is `SET` (any case, `FieldInstruction`'s parse:
the first word) emits no runs from its result, in both forms and every view, as docx4j's `hiddenResult`; its `TextField`
result is `""`, or `null` with `field.no_result` where the field has no result content, as docx4j's. The bookmark text is
untouched. The Office JS readers are not changed: `Paragraph.text` reads Office JS's characters, and
what Word's `paragraph.text` gives for a `SET` is unmeasured. Tests: `text-model.test.mjs` on the probe's Word save
(`S01_SET = ` and `S02_REF_SET = 42`; the probe copied into `test/fixtures/fields/` with its README's case lines, or
read from docx4j's checkout as the revisions tests' fixtures are, D1) and on built complex and simple forms. No golden
moves: no fixture under `test/fixtures/` or `test/text-extraction/` holds a `SET` (checked 2026-11-02).

The other half of `4b066a369`, a `LISTNUM` or `AUTONUM*` in a header, footer or note keeping its stored result under
`fields: update` (the main-story-only guard seeing the field's part), is phase 5a's: `fields: update` is refused here
until then. Section 23.3's rule for the five fields takes it.

| # | Decision | Recommendation |
|---|---|---|
| D1 | The oracle | Copy `expr-probe-r1.docx` and Word's save into `test/fixtures/fields/` (two files, with docx4j's commit in `test/README.md`), since this package's tests read no file from the docx4j checkout at run time |
| D2 | When it lands | On its own, before the suite copy: a claimed requirement read wrongly, one small change, no suite row or golden moving |

**Decided 2026-11-02, D1 and D2 as recommended** (Jason, with sections 24 and 25; his words are in section 24.6).

### 26.1 Implemented (2026-11-02)

Jason: "commit then go for section 26, then section 25". docx4j's rule, ported as it stands at `4b066a369`:
- `FieldState.hiddenResult`, set at a complex field's `separate` when its code's first word is `SET` (any case), and
  carried when the field runs on into another block; `text()` adds nothing, and appends nothing to any field's result
  or open bookmark, while a field so marked is open. Its `TextField` result is `''` where it was separated, else
  `undefined` with `field.no_result`, as before.
- A `w:fldSimple` whose first word is `SET` reads its content through the same capture marked hidden, and records `''`
  where the element holds content, else `undefined` with `field.no_result`.
- Under `field_codes` the code is still read; `hidden: true` shows no more (a SET's result is not hidden text).
- **A departure, small:** docx4j's complex form tests the trimmed code for `SET ` or `SET` (`regionMatches`), so a
  tab after the name escapes it there; here both forms take the first token, as docx4j's simple form does
  (`FieldInstruction.parse`). Word writes a space.
- The field's code and the bookmark are untouched, and the Office JS readers unchanged (`Paragraph.text` reads Office
  JS's characters).

Tests (`text-model.test.mjs`, 2): the built forms, complex and simple, with and without a stored result, lower case,
and `SETTLE` (not a SET), in the three views, with `hidden` and with `field_codes`; and D1's copies in
`test/fixtures/fields/` (docx4j `f9992c7eb`, `test/README.md`), read line for line as Word shows them: `S01_SET = `,
`S06_SET_STRING = ` and `S09_SET_NESTED = ` on both, the `REF`s `42`, `Hello World` and `42` on Word's save and docx4j's
`OLD` on the probe. Before the change the SETs read `42` and `OLD`. No golden moved: no document with a text golden
holds a `SET`; the two copies have none until section 24's recut (D5), and the weekly workflow reports them as new
until then. 1,648 tests pass.

## 27. REQ-509 as Word shows a bound control (WD 0.62, the behaviour model's D34; proposed 2026-11-02, implemented 2026-12-30)

The portfolio session's hand-off (docx4j-portfolio-10, 2026-11-02): Jason ruled D34 for Word ("i'd rule D34 for Word,
unless it has any impact on our opendope processing???", then "yes"; the docx4j session checked it has none, since
docx4j's OpenDoPE generator never calls the text model), and WD 0.62 (docx4j-portfolio `59a3ae0`) rewrites REQ-509. For a
control bound by `w:dataBinding`, in a story, a header or footer, or any of the three property stores, the extractor
returns the bound value where the binding resolves (a `w:storeItemID` naming no part resolved to the part the XPath fits),
the surface where it does not, and the placeholder where the value is empty and the control shows one, read **as Word
shows it**:
- a control with no kind element, or with `w:text`, as plain text (Word treats a bound control as plain text either way);
- a date (`w:date`) by its `w:dateFormat` in the DATE picture language (REQ-506), deterministically: without a `w:lid` the
  document's default language, a stored time as stored, never in a machine's zone;
- a drop-down list as the text of the item whose value matches; a combo box as its value (0.63: as a drop-down); a check box
  as its checked or unchecked glyph;
- a repeating section as one item per XML node its XPath selects, each item's controls bound within that node, the stored
  items kept where it selects none.

Two kept the surface until Word was measured: a control with an explicit `w:richText` and a binding (docx4j's generator
leaves it unbound by design), and an OpenDoPE XHTML or Flat OPC control (`od:ContentType=application/xhtml+xml` or
`od:progid=Word.Document` in its `w:tag`) that also carries a binding. **WD 0.63** (docx4j-portfolio `fc56772`, from Jason's
Word 365 run of docx4j CR-072's phase 0 probe, docx4j `41cb2e433`) drops the first: Word binds an explicit `w:richText`
control, inline (RX1) and block-level (RX2), refreshing a stale surface on an ordinary open and saving `w:text` in place of
`w:richText`, so `w:text`, no kind element and `w:richText` all read the bound value as plain text. The OpenDoPE-tag
exception stays. The same run settles a combo box (section 27.3, D3). Before 0.62 REQ-509 read a rich-text binding's and
the typed controls' surface. docx4j's text-model CR is its CR-072 (`8166c82f9`, "Bound content controls in the text model,
read as Word shows them": phase 0 Jason's Word probe of the explicit `w:richText` case, phases 1 and 2 docx4j's, phase 3 the
hand-off here and to docx4j-python); `core-ts/CR-012.27` depends on it (docx4j-portfolio `b92f1bf`).

### 27.1 Here today (measured 2026-11-02, with CR-020's build)

Each of the share's `bind-fun/` probes read by `Texts.of` (headers and footers included), against Word 365's save of it
read with `bindings: surface`, which is what Word showed:
- **Already as 0.62 has it:** a header's binding (`bind-plain` B9); the three property stores (`bind-props` PR1 to PR4: core,
  extended and the cover page properties' custom XML part); a stale `w:storeItemID` (CR-020: `bind-plain` B7, the two-parts
  and no-part probes); an unprocessed OpenDoPE template (`opendope-template`, OD1 bound, the others their surfaces); a
  repeating section whose XPath selects no node (`bind-repeating-zero`, the stored item kept).
- **Differs, and 0.62 settles it as Word:** `bind-plain` B8, an untyped control (`B8_RICH_STALE_SURFACE`, Word
  `B10_XML_VALUE`; CR-020 section 8.1); `bind-typed`'s four: DT1 `1 January 2001` (Word `22 October 2026`), DD2
  `DD2_FIRST_ITEM` (`DD2_SECOND_ITEM`), CB3 `CB3_FIRST_ITEM` (`CB3_XML_FREE_TEXT`), CK4 `☐` (`☒`); every date control of
  docx4j CR-058's two date probes (19, their `DFn_STALE` and `TWn_STALE` surfaces, where 0.62 gives the nominal forms
  CR-020 measured: Word's on a machine at UTC+11 differ where a time is stored with a `Z` or an offset, by 0.62's design);
  and `bind-repeating-ns0`, one item here (`RS_ITEM_A`) where Word shows three (`RS_ITEM_A` to `C`).
- **`bind-rich-flatopc` RT1**, untyped and bound by `w:dataBinding` to a node holding escaped Flat OPC (no tag): Word showed the
  markup as text and saved the control with `w:text`, so 0.62's plain-text rule is Word's there. `applyBindings` leaves
  such a control alone (CR-002 section 40: a Flat OPC value is content, never a control's text); the bind is not the text
  model's business, and stays.
- `bind-repeating`, whose inner bindings Word rewrote to a prefix their mappings don't declare, shows three empty items in
  Word: Word's own fault, not a reading to follow (the share's README).
- `bind-rich-explicit` (docx4j CR-072 phase 0, Word's save `bind-rich-explicit-word365.docx` on the share): all five differ
  here, each read as its surface; Word shows RX1 `RX1_XML_VALUE`, RX2 `RX2_XML_VALUE`, RX3 `RX3_XML_VALUE`, CB4
  `CB4_SECOND_ITEM` (`w:lastValue="c2"`) and CB5 `CB5_SECOND_ITEM` (`w:lastValue` the same: no item's value matches).
  `applyBindings` gives Word's four and leaves RX1, a run-level explicit `w:richText` control (CR-002 section 61.7).

**What moves.** Of the 335 documents under `test/fixtures/` and `test/text-extraction/`, six hold a binding 0.62 reads
differently: `invoice2013.docx` (a date, a check box, a repeating section), check 35's `35-input.docx` and `35d-editor.docx`
(untyped controls; the second a repeating section), and three of check 56's files (untyped). The first three have text
goldens (section 20), so their docx4j answers move with docx4j's CR. No suite row moves: case 23 is a `w:text` binding,
case 67 the inspector's.

### 27.2 Proposed

In the extractor (`Extractor.bound`, `TextContext.boundValue`), as docx4j's text-model CR has it, held to its answers:
1. **Which controls.** A `w:dataBinding` with no kind element, with `w:text` or with `w:richText` reads its bound value as
   plain text (today `w:text` only; WD 0.63); one whose `w:tag` names `od:ContentType=application/xhtml+xml` or
   `od:progid=Word.Document` keeps its surface. `w15:dataBinding` is not REQ-509's and keeps its surface.
2. **The typed kinds**, through the bind's own readers, moved where both need them: a date by `formatDate` (CR-020's
   `am/pm`) over the nominal date (`dateOf`), its language `w:lid`, else `w:docDefaults`' (the resolver's), else `en-US`; a
   value that is no date as stored; a drop-down's or a combo box's matching item's display text, else the value (WD 0.63); a
   check box's glyph from `w14:checkedState` or `w14:uncheckedState` (Word's `☒` and `☐` where they name none), true by the
   bind's reading (`true`, `1`, `on`, `yes`). The empty value and the placeholder as today. `sdt.binding_differs` for each,
   comparing the surface with the value **as shown** (the formatted date, the item's text, the glyph), never with the
   stored XML value: docx4j's inspector compared the raw value and flagged a correctly bound date as stale
   (`sdt.stored_surface`, fixed in its CR-072 phase 1). Today the comparison is safe, since only a `w:text` control's value
   is read, and that is shown as stored.
3. **Repeating sections**: one item per node, the inner bindings' XPaths taken within that node, the items beyond the stored
   ones made from the first stored item; their addresses and runs as docx4j's CR gives them, with no `officeOffset` (their
   text is in no `Paragraph.text`).
4. **Not changed:** the Office JS readers (`Paragraph.text`, `search`, `ContentControl.text`), which read the document as
   it is held, as section 26 left them, and `applyBindings`, which is the bind.

### 27.3 Decisions for Jason

| # | Decision | Recommendation |
|---|---|---|
| D1 | When it lands | After docx4j's text-model CR, held to it, with the three goldens recut from docx4j in the same change (section 24's D5 way), since parity is zero differences and `invoice2013` and check 35's two move; nothing before |
| D2 | A bound date's zone in the text model | Nominal always, as 0.62 says ("one document gives one text everywhere"), whatever `pkg.boundDatesConvertedAsWord` asks of the bind (CR-018): the opt-in stays the bind's, and a reading's text never depends on the client's zone |
| D3 | A combo box whose value matches an item | **Settled by Word, no decision** (WD 0.63, `bind-rich-explicit` CB4 and CB5): the display text of the item whose value is the bound value, else the bound value, as a drop-down and as `applyBindings` already writes both kinds (`bindings.mts`). The recommendation was the value, as 0.62 had it |
| D4 | Repeating sections | In this section, after docx4j's CR has defined the items' addresses; if docx4j lands them in a later phase, so does this, the rest landing first |

**D3's probe and exception 1's** (2026-11-02; Word's run of it is WD 0.63's, recorded above): docx4j CR-072 phase 0's `bind-rich-explicit.docx` (docx4j `6085bd9a2`, on the
share in `bind-fun/`, awaiting Jason's Word run), each control with a stale surface: RX1 inline and RX2 block-level explicit
`w:richText` bound to a plain value, RX3 B8's shape, CB4 a combo box bound to `c2` (the value of the item shown as
`CB4_SECOND_ITEM`), CB5 bound to the display text `CB5_SECOND_ITEM` (its value `c2`). Here today the text model reads every
surface (only a `w:text` binding is read). `applyBindings` leaves RX1 (run-level explicit `w:richText`: the bind's
deferral) and binds RX2 (`RX2_XML_VALUE`: a bound block control is plain text, CR-002 section 61 H4), RX3 (`RX3_XML_VALUE`),
CB4 and CB5 (`CB4_SECOND_ITEM`, `CB5_SECOND_ITEM`, as docx4j's generator, which leaves RX1 and RX2). Check 56 already
measured part of exception 1 at block level (CR-002 section 61.3): Word gave a bound explicit `w:richText` block control
`<w:text/>` on save, Office JS reported it `PlainText`, and its repair of 56c refilled it from its node; that file's
surfaces equalled their nodes, so a refresh on an ordinary open is what RX2 adds.

### 27.4 What was built: a linked control read by the portfolio's policy (2026-12-30)

Jason, 2026-12-30: "yes", to starting this after docx4j's version and seeing the result before a commit. Between the proposal
above and now two things settled it further: docx4j built it (its CR-072 sections 3 to 10 and CR-106 sections 5 to 8, at
`4f78b9c15`), and Jason took the portfolio's policy, `docs/bound_controls_round_more_than_one_value.md`, whose rules 1, 4, 5
and 6 say how such a control reads. D1 to D4 are as recommended.

**The value** (`boundValues.mts`, docx4j's `BoundValues`):

| The control | Reads as |
|---|---|
| No type, `w:text` or `w:richText`, linked by `w:dataBinding` | the value, plain text |
| `w:date` with a format | the date by its `w:dateFormat`, nominal, in no zone; its `w:lid`, else the document's default language, else `default_language`; a value that is no date as stored |
| `w:dropDownList`, `w:comboBox` | the matching item's display text, else the value |
| `w14:checkbox` | its own ticked or unticked character, ticked for exactly `true` or `1` |
| Any type linked by `w15:dataBinding` | as above; with no type the value, unless it is a whole document (Flat OPC); with `w:richText` what is stored |
| A picture, a group; a date with no format; an OpenDoPE XHTML, `Word.Document` or position condition tag | what is stored |

An empty value with a placeholder showing reads as the placeholder. `sdt.binding_differs` compares what is stored with the
value **as shown**. `bindings: surface` still reads what is stored everywhere.

**The place** (`linkedPlace.mts`, docx4j's `LinkedPlace`):
- **One value's place** (a paragraph, several, one cell, a table of one cell) reads as the value. A block control's value is one
  paragraph in its first paragraph's style and numbering.
- **More than one** (a row, several cells, a larger table, a table and a paragraph, a cell holding a table, other controls)
  reads as what is stored, with `sdt.binding_differs`, each linked control inside by its own value.
- **At `repair: 'word'`** it reads as Word's repair leaves it, the value in one cell or paragraph and the rest gone, and the
  result's `repaired` is `word`. Where the stored text is the value already, or the node holds elements, Word keeps what is
  there, and so does this. `repair: 'all'` reads what is stored, since that repair deletes text.

**`repair: 'word'` changes only what is read here.** Filling and saving at that setting still leave such a control as it is,
where the policy's rules 5 and 5a have a save write what the reading showed. docx4j does (`LinkedPlaceRepair`); this package
doesn't yet, and README's "Repairs" says so (P11).

### 27.5 Repeating sections

A `w15:repeatingSection` has an item for each node its XPath selects. A stored item is read as it is. For a node with none the
first is read again, its XPaths rewritten to that node (`repeatXPath.mts`, docx4j's `XPathEnhancerParser`), at the first item's
address and with no `officeOffset`. An item past the last node isn't read; where no node is selected the stored items stay.
docx4j's limit is kept: 5,000,000 objects read again, so a small file with a large store can't make a text of any size.

### 27.6 The inspector

`sdt.stored_surface`, stored text a reader of the output won't see, now follows the same rules, so it is raised exactly where
the text reads something else. It covers every type above and `w15:dataBinding`, where it knew `w:text` alone.

### 27.7 A long table of linked fields took minutes, to read and to fill (in 0.9.0 too)

Found by the test for section 27.5's limit. The optional `xpath` package, which evaluates XPath in Node, sorts all of a step's
nodes again for every `[n]`, and its sort walks the siblings. So `/data/row[37]/name` cost the square of the rows, and a
document the cube. Five linked fields a row:

| Rows | Read, before | Fill, before | Read, now | Fill, now |
|---|---|---|---|---|
| 100 | 0.9 s | 0.7 s | | |
| 200 | 5.0 s | 4.7 s | | |
| 400 | 43.6 s | 42.6 s | 0.3 s | 0.2 s |
| 5,000 | | | 2.1 s | 2.2 s |

`DefaultXPathEngine` now walks a plain path itself (`selectPlainPath`): from the root, by names and places, perhaps ending in an
attribute, which is what Word and a repeat's processing write. Anything else still goes to the package. The two were compared on
480,000 random paths, 44,000 of them selecting something, with no difference. A browser's own `document.evaluate` is used as before.

**A name now matches in its own case.** The package takes `/data/Name` for `/data/name` in Node (CR-005 section 7 records it), and so
did the bind. XPath doesn't, nor does a browser or docx4j, and nor does the walk, so a control whose XPath has the wrong case is no
longer filled in Node. What Word does with one hasn't been measured. The walk was held to FontoXPath on random paths in mixed case. Any other
expression (`//name`, a predicate that isn't a place) goes to the package and keeps the fault; `xpath-fonto.test.mjs` pins it.

### 27.8 How it was checked

- **Word 365's saves.** Thirteen probes of October and November, each read here and held to the text Word saved: nine alike. The
  other four are a time in the PC's zone (D2), an empty date's prompt of five spaces, text typed during the run, and
  `bind-repeating`, a fault of Word's own.
- **Word 365's repairs.** docx4j-python's rounds cr049-e and cr014-nc, 43 files, at `repair: 'word'`: 38 are Word's text exactly.
  In three Word joined what follows to the value, and in two it draws the five-space prompt; neither is followed.
- **docx4j's own table,** `LinkedPlaceTest`: 33 files in each of three modes, all alike.
- **docx4j's answers** (`4f78b9c15`) on 1,638 documents, its test resources and python's among them: 422 differed before and 149
  do now, none of them newly. What is left is equations, charts and the like, phase 5's, but for two of docx4j-python's
  files, each in the set twice, where a linked control stands in an `mc:AlternateContent` and only the address differs (CR-013).
- **Random documents,** controls of every type and place nested at random: 5,500 at the default setting and 2,000 with
  `mc:AlternateContent` (its warnings aside, a load option apart) read alike; and 2,500 at `repair: 'word'` and at `'all'`, against
  docx4j with its uncommitted follow-up to round cr049-e. No difference.
- **The policy's rule 6,** that the text read before a fill is the text after it: over the rounds' 118 files, but for four with an
  empty value, where the fill writes a prompt; and over 2,873 random documents, but for 16, section 27.9's table of one cell.
- **The text goldens.** Five move, and are cut again from `4f78b9c15`: `invoice2013`, check 34's `34a-mapped` and `34b-tracked`,
  and check 35's `35-input` and `35d-editor`. The other 333 are the same at that commit.

`test/bound-reading.test.mjs` has these, with docx4j's `BoundControlTextTest`, `LinkedPlaceTest` and `XPathEnhancerTest` mirrored.

**Fixed on the way:** a list's or combo box's item with no display text was filled as nothing. It is filled as its value, as
docx4j has it.

### 27.9 Where it departs, and what is left

**From Word,** as docx4j does:
- A line feed in the value of a control that isn't multi-line is read. Word, and the fill here, run the lines together.
- Spaces round a value are read. The fill trims them.

**From the specification** (REQ-509 at WD 0.115, committed 30 December 2026; otherwise followed):
- A rich-text control linked by `w15:dataBinding` to a whole document reads as stored, where REQ-509 has it read as that
  document's text. docx4j reads it as stored too. The fill does put the document there, so it is read once filled.

**From docx4j:**
- A check box bound to `true` with a line feed beside it reads as stored, as Word leaves it. docx4j has it unticked.
- `w:customXml` round a control's rows or cells is looked through.
- `sdt.stored_surface` isn't raised where the text does read what is stored. docx4j raises it in two such cases, a node holding
  elements at `repair: 'word'`, and (uncommitted) a `w15` link round nothing but an OpenDoPE control. Reported.

**From this package's own fill,** the text being Word's or docx4j's:
- A list, date or check box, or a `w15` link, round a table of one cell is read by its value, and the fill leaves it (CR-002
  section 73).
- A control whose only inner controls state OpenDoPE structure (`od:condition`, `od:repeat`, ...) is read by its value, since such a
  control isn't content of its own (REQ-509, policy P3). The fill leaves it, as docx4j-python's does.
- A run-level `w:richText` control, and an untyped one whose node holds a whole document by `w:dataBinding`, are read as the
  value, as Word shows them, and the fill leaves them (CR-002 sections 40 and 61.7).

**Left:** the fill and the save at `repair: 'word'` and `'all'` (rules 5 and 5a; REQ-207), the fill of the one-cell table above, and
a whole document linked by `w15:dataBinding` read before it is filled.

## 28. A styles, numbering or settings part that cannot be read: `part.not_read` (WD 0.66 REQ-801; proposed 2026-11-03)

This is the portfolio's hand-off (docx4j-portfolio-10, 2026-11-03). docx4j-python's CR-031 (Q4) raised the question:
should a reading warn when a styles, numbering, settings or font-table part cannot be read? The WD carried it as 0.65's
open item under REQ-801, and both docx4j and this package measured it the same day (this package's measurement is
section 28.1). Jason ruled "part.not_read as recommended" (relayed through the python session), and WD 0.66
(docx4j-portfolio `bfcd03a`) states the rule in REQ-801:
- **When.** `part.not_read` is raised once per part, where a part that the reading consulted and needed for this
  document, but does not emit, cannot be read.
- **Which parts.** They are named by what they supply, not by a fixed list:
  - a numbering part: the labels, and the clause addresses built from them;
  - a styles part: what a style gives a paragraph or run (numbering, hidden text, `w:caps` and `w:smallCaps`, a frame,
    a table style's header rows);
  - a settings part: `updateFields`, forms protection and the even header (and the caps language until WD 0.80, section
    24.8);
  - the font table: only where a reading consults it, which this package's never does.
- **What it says and what happens.** Its selector is the part's name. The reading proceeds as it would for a package
  that lacks the part, and the result is marked by the warning, not refused.
- **A part not needed.** One the document didn't need raises nothing: a numbering part in a document with no numbered
  paragraph loses nothing. So an implementation that parses eagerly raises on first need, not on load.
- `content.not_read` is not reused for it, since that one names content at an address.

docx4j has the same hand-off, and python amends its CR-031 itself. The xmldom console noise measured below belongs to
`@docx4j/jsonix` and is outside this section.

### 28.1 Here today (measured 2026-11-03, `504dbb4` with CR-021 uncommitted)

**The probe**, built in memory, a paragraph or run for each thing a part supplies:
- a paragraph numbered by its style (`%1.`) and one numbered directly (`%1)`);
- a run hidden by a character style, and one hidden directly;
- a run in a character style with `w:caps`, and one with `w:caps` directly;
- a `w:ins`;
- a paragraph hidden by its paragraph style, and one framed by its style;
- `w:lang` `tr-TR` in the document defaults;
- settings with `w:updateFields` and `w:evenAndOddHeaders`, the section showing a default and an even header.

Each of `styles.xml`, `numbering.xml` and `settings.xml` was cut to half its length (not well formed), one at a time,
and each was also left out, for comparison. Each file was read by `Texts.of` with `list_labels: true` and headers
included, in the three views (which differ only by the `w:ins` in every case).

| The package | Labels | Hidden by a style | Hidden directly | Even header, `fields_update_on_open` |
|---|---|---|---|---|
| intact | `1.` and `a)` | left out | left out | shown, true |
| styles not well formed | **none**: the direct `a)` lost too | shown | left out | shown, true |
| styles absent | `a)` only | shown | left out | shown, true |
| numbering not well formed | none | **shown**: the styles lost too | left out | shown, true |
| numbering absent | none | left out | left out | shown, true |
| settings not well formed | `1.` and `a)` | left out | left out | gone, false |
| settings absent | the same as not well formed | | | |

- **The two refused together.** `PropertyResolver.create` reads the styles and numbering parts together and refuses
  if either cannot be read (`readOrRefuse`, CR-001 section 26). `pkg.getNumberingEmulator()` waits on that resolver.
  `PackageTrees.read` catches each failure and silently drops the resolver, the numbering, or both. So a styles part
  that cannot be read costs the direct labels too, and a numbering part that cannot be read costs the styles too.
  Neither happens when the part is absent.
- **Settings already reads as absent.** The resolver logs a warning (compatibility mode 12), and `readQuietly` passes
  over the part.
- **Nothing to compare for caps and frames.** `w:caps` is not applied yet (section 24 is not built), so the caps runs
  read in lower case throughout, and the framed paragraph reads the same in every case. The text model consults no font
  table and no theme.
- **No warning anywhere.** There is none on the result, on `pkg.warnings` or on the part. `content.not_read` covers
  only the story parts (section 25).
- **The console.** xmldom prints two or three lines on every parse attempt. A failed parse isn't kept, so the part is
  parsed again on each reading: 8 attempts, two in each of the three readings and one in each of the content API's two calls.
- **Load and content API.** The load never refuses. The content API refuses a styles or numbering part at first use
  (`getBody`, `getPropertyResolver`: "The document cannot be opened: its styles part could not be read, ...", CR-001
  section 26, released in 0.5.0), and tolerates a settings part.
- **docx4j's side finding (b) is not so here.** A package with no styles part gains none from a reading, and a save
  afterwards writes only the relationships parts, as every save does.

### 28.2 Proposed

1. **The resolver without the unreadable part.** `PropertyResolver.create` gains an option, used by the text model
   only, that leaves out a styles or numbering part that cannot be read, as for a package that lacks it, and says which
   parts it left out. `PackageTrees.read` takes it where `pkg.getPropertyResolver()` refuses. The package's own resolver
   is never set from it, so:
   - the content API still refuses (CR-001 section 26);
   - a part put right with `setXml` is read again on the next reading.
2. **The numbering where the styles cannot be read.** The definitions are read directly (`getDefinitions()`), not
   through `pkg.getNumberingEmulator()`, which waits on the package's resolver. The paragraphs are counted by the text
   model's own `Emulator` over those definitions and its resolver. This keeps the direct labels, and keeps nothing on
   the numbering part: its `getEmulator()` would otherwise keep an emulator built with no resolver. An intact package
   reads exactly as now.
3. **The warning.** `TextWarning.PART_NOT_READ` (`part.not_read`), its `partName` the part's name (the selector), no
   address. It is raised once per part per result, and for no part unless the reading needs it:
   - **numbering**: at the first paragraph the reading takes whose effective `w:numPr` names a `w:numId` other than 0
     (directly, or by a style where the styles part could be read). This holds with labels off too, since the block's
     `numbering` carries the level's format and text from the part;
   - **styles**: at the first paragraph or table the reading takes, since each is resolved through the part's defaults
     and its default paragraph style. A reading that takes no block raises nothing;
   - **settings**: on every reading of a package whose settings part cannot be read, since every result's metadata
     carries `fields_update_on_open` from it (REQ-801). The part also supplies the even header (REQ-502) when headers or
     footers are included. It no longer supplies the caps language (WD 0.80, section 24.8);
   - **never** for the font table or the theme, which the text model doesn't consult.

   The part overloads (`Texts.of(part)`) follow the same rules for their own reading. The content overload with no
   package reads no parts.
4. **Not changed:**
   - the load, and the content API's refusal (CR-001 section 26);
   - the Office JS readers;
   - `content.not_read`;
   - the logged warnings;
   - the xmldom console noise (a `@docx4j/jsonix` matter, `Jsonix.DOM.parse` giving xmldom no `onError`).
5. **Tests** (`text-model.test.mjs`), on 28.1's probe built in memory:
   - each part not well formed reads as that part absent, in the three views, with labels on and off, plus exactly one
     `part.not_read` naming the part;
   - a numbering part not well formed in a document with no numbered paragraph raises nothing;
   - a settings part not well formed raises on every reading;
   - the content API still refuses, and the package's resolver stays unbuilt;
   - a part put right is read on the next reading;
   - a save after the readings copies the untouched parts byte for byte.

   docx4j's fixture (an intact file, three not well formed and three absent, proposed beside the compact probe) is
   copied here as the companion when it lands. No golden and no suite row moves: none holds an unreadable part.

### 28.3 Decisions for Jason

Jason, 2026-11-04: "section 28: D1 and D2 as recommended; D3 Custom XML data stores yes, can comment extras affect text
output? D4: as recommended". D3's (b) was ruled in WD 0.76 (section 28.5); (a) is still open (section 28.6 has the answer to
the question).

| # | Decision | Recommendation |
|---|---|---|
| D1 | When it lands | On its own, now that Jason has ruled. It touches `TextContext.mts`, the extractor's warnings and an option on `PropertyResolver.create`; no golden or suite row moves |
| D2 | When each part counts as needed | 28.2 item 3: numbering at the first numbered paragraph, styles at the first block, settings on every reading (the metadata always carries `fields_update_on_open`); docx4j's answers compared when its fixture lands, a difference taken to the WD |
| D3 | Parts beyond the WD's three | The WD's three only, for now. Three other parts are consulted and not emitted: the comments' extended part (a comment's done state and its parent, when comments are included), the document properties (emitted as metadata, REQ-515) and the custom XML stores (bindings, REQ-509, whose NOTE has a binding that doesn't resolve keep its surface). Today each is passed over silently when it can't be read. These go to the WD's owner, and nothing is raised for them until the WD names them |

**D3 is WD 0.67's open item under REQ-801** (docx4j-portfolio `f8a5489`, 2026-11-03), whose owner is Jason. The
portfolio recommends:
- **(a) The comments' extended part** raises `part.not_read` where comments are in scope (`comments: true`), since
  the block model then emits a comment's done state and its parent and loses both. It raises nothing where they are out
  of scope.
- **(b) A document-properties part** raises it where the result carries metadata (REQ-515), or a property field is read
  under `fields: update`. "Does not emit" is read as "is not a story part", and the properties have no address for
  `content.not_read`. `fields: update` is phase 5a's here.
- **(c) A custom XML store**, as WD 0.69 revises it (docx4j-portfolio `e641f62`, 2026-11-03), has no carve-out. Jason
  ran docx4j's store-not-read probe in Word 365. Word repairs a document whose store is not well formed. It reads the
  store as absent and drops it on save, and it binds a control naming that store to the store whose root the XPath
  fits. That is REQ-509's repair for a `w:storeItemID` naming no part (CR-020 here). So:
  - a store that cannot be read is read as absent;
  - a binding naming it resolves under that repair, else to its surface;
  - `part.not_read` is raised once, naming the store, where a binding in scope names it;
  - `sdt.binding_differs` is raised as usual where the value shown differs from the surface.

  With a single store the surface still shows, since nothing else fits. The WD leaves one question open: which store Word
  takes when several fit. docx4j takes the first whose XPath selects a node, as CR-020's resolver does. The previous
  recommendation (WD 0.67) kept the surface and raised no `sdt.binding_differs`; WD 0.69 replaces it.

  Measured on 2026-11-03 against `504dbb4`, with CR-021 uncommitted. The probe was CR-020's `bind-plain-two-parts.docx`
  with `item1.xml` made not well formed, built in memory:
  - **B1.** Its binding names `item1` by its own ID. It shows its surface, `B1_STALE_SURFACE`, and raises no warning,
    because the unreadable store is still a candidate in `PackageTrees.readStores`. The resolver matches the ID, then
    finds no document to read. When `item2` is given a `b1` of its own (`B1_PART2`), B1 still shows its surface. WD 0.69
    reads `B1_PART2` there, with `sdt.binding_differs`.
  - **B7 and B11.** Their stale ID already resolves as WD 0.69 has it: the unreadable store fits nothing, so B7 moves
    from part 1 to part 2.
  - **Here, (c) needs two changes:** `readStores` leaves an unreadable store out of the resolver's candidates, and keeps
    its ID so that `part.not_read` can be raised.
  - **The content API.** `pkg.customXmlParts.load()` throws the parser's `ParseError` for the whole collection, so
    `XmlMapping` and the bind cannot run. Word's repair suggests the content API should also read the store as absent.
    That is outside the WD, and it goes to Jason as a question of its own; nothing is written for it here.

D3 follows the ruling. If Jason takes the three, item 3 of 28.2 gains them with the same once-per-result rule, read
through `PackageTrees.read`'s `readQuietly` and `readStores`, which pass over each such part silently today.

### 28.4 docx4j's build and its fixture (2026-11-03)

docx4j built the rule as its CR-046 section 10 (`3ad164bdf`, `VERSION_17_3_6`, unpushed). Its fixture is now WD 0.68's
Appendix A.8 (docx4j-portfolio `6ffa998`): `docx4j-core-tests/src/test/resources/text-extraction/part-not-read/`, made
by `build_part_not_read.py`.
- **The eight files.** One intact file; styles, numbering and settings each not well formed (cut to two thirds) and
  each absent; and `numbering-unneeded`, two plain paragraphs over a numbering part not well formed.
- **The expected results.** The plain text in the three views (`expected/<fixture>.<view>.txt`), with
  `list_labels: true` and `small_caps: upper`, and `expected-warnings.tsv`.
- **What they say.** Each not-well-formed file reads as its absent twin, plus one `part.not_read` naming the part, and
  `numbering-unneeded` raises nothing.

The fixture is the companion for this section, not a dependency.

**docx4j's "needed" agrees with D2:**
- styles when a paragraph or run first asks for the resolver;
- numbering for a paragraph with a `w:numId`;
- settings for `fields_update_on_open`, so on every reading, as well as forms protection, the caps language and
  `w:evenAndOddHeaders` where a section has an even header or footer;
- never the font table.

Whether a `w:numId` of 0 counts is not said. Here it would not (28.2 item 3), and the fixture holds none. docx4j's fix
(a) is 28.2 item 2's: the numbering resolved with no property resolver where the styles part cannot be read, so a direct
`w:numId` is counted.

**The fixture read here today** (`504dbb4`, the files taken from `3ad164bdf` into a scratch directory; `Texts.of`,
`PlainText`, `list_labels: true`): **3 of the 24 readings equal docx4j's**, `numbering-unneeded`'s three. The rest differ
in two ways:
- **Capitals: all 21.** Section 24 is not built, so `w:caps` is not applied and the `small_caps` option is refused. The
  three caps lines read in lower case: `istanbul caps-by-style`, `small caps by style`, `istanbul direct caps`.
- **The two defects of 28.1: six readings.** `numbering` shows `hidden-by-style` in its three views (the styles lost
  with it). `styles` loses `1.` and `2.`, the direct labels, in its three views.

Everything else equals docx4j's in every view: the labels by style (`Article I`, `Article II`), the direct labels, the
hidden text and the revisions. No warning is raised anywhere. With this section built, every reading would equal
docx4j's but for the caps lines, which wait on section 24.

Read again after section 24 was built (2026-11-03, `small_caps: upper` as docx4j's expected texts are cut): **18 of the
24 readings equal docx4j's**, every caps line among them. The six that differ are this section's two defects, as above:
`numbering` loses the styles (`hidden-by-style` shown, `istanbul caps-by-style` and `small caps by style` as stored), and
`styles` loses the direct labels. The intact reading's language of last resort, `w:themeFontLang`, agrees with docx4j's.
WD 0.72's open item under REQ-801 (portfolio `0c98d97`) would strike that link: Word maps by its editing language. That
would change that expected text and section 24's chain together. It also has Word give a numbered paragraph with no
numbering part a default list. Both are Jason's rulings; nothing here moves until he rules.

WD 0.73 (portfolio `4af37ec`, 2026-11-04) adds Jason's recheck of two relationships parts in Word 365. Word keeps the
relationships parsed before the error:
- **`word/_rels/document.xml.rels` cut after its third relationship.** Word keeps the styles, numbering and settings, and
  loses only the comments relationship: the references remain, and the comments are empty.
- **`_rels/.rels` cut after the main document's relationship.** Word keeps the main part and loses the three property
  parts: TITLE and Company are empty, and Custom1 gives the unknown-property error.

Here the load refuses either file, naming the part. Measured on 2026-11-04 on `loadAndSave.docx`, each part cut after
its first and third relationship: `PartUnmarshalException: /word/_rels/document.xml.rels: Malformed XML (line 2, column
488)`, and the same for `/_rels/.rels`. The WD's new open item under REQ-801 recommends (i):
- the relationships parsed before the error kept, with `part.not_read` naming the relationships part and the count kept;
- the parts the lost relationships named read as absent, each with its own warning where consulted;
- the same rule for every part that is not a story part: the root's complete children before the first error kept, the
  rest absent, with `part.not_read` and the count;
- a story part refused as now.

If Jason takes (i), the load here keeps the prefix of a broken relationships part with the warning; this section's
styles reading keeps the complete styles before the error; and the fixture's late-cut expected texts become Word's. If
he keeps the refusal, this package stands as it is. The same WD measures a numbered paragraph with no numbering part:
Word counts on one shared counter after the direct instance restarts (1, 1, 2, 3, 4 on heading, item, item, heading,
item). The recommendation is now Word's default definition under REQ-510's model: the style's instance plain, the direct
instance with `startOverride` 1 on every level. That would reach both the absent-part reading here and this section's
unreadable one. Nothing moves until he rules.

| # | Decision | Recommendation |
|---|---|---|
| D4 | The fixture | Copied with the build (D1) into `test/part-not-read/`, outside `fixtures/` and `text-extraction/` so that no text golden is wanted, unedited, with a SHA-1 manifest naming `3ad164bdf`. Each reading held to docx4j's expected text and `expected-warnings.tsv`, the caps lines pending section 24, each pending line required to still differ, so that section 24's landing announces itself |

D4 as revised on 2026-11-04 and decided the same day: the build is tested on 28.1's probe, built in memory, and docx4j's
fixture is copied once docx4j has recut it. Its expected texts were behind on two rulings. The caps lines moved in docx4j
`7af22e9dd` (WD 0.80). The default list (WD 0.76) waits on docx4j's CR-046 section 11.

### 28.5 WD 0.76's rulings (2026-11-04)

Jason ruled three of the WD's open items (docx4j-portfolio `7c5ee35`, relayed by docx4j-portfolio-10). Each changes
28.2 when it is built. The build still waits for D1.

1. **A properties part that cannot be read** (D3's (b)) reads as absent, with `part.not_read` once per part, where the
   result carries metadata (REQ-515) or `fields: update` reads it. Here the metadata is read through `readQuietly`,
   which passes over such a part silently today, so 28.2 item 3 gains the core, app and custom parts, raised where
   `metadata: true`. `fields: update` is phase 5a's.
2. **No numbering part, or one that cannot be read** (REQ-510 with REQ-801). A numbered paragraph is counted as
   REQ-510's model counts Word's default definition: one nine-level decimal `w:abstractNum`, level n's text
   `%{n+1}.`, the style's instance plain, and the direct instance with a `w:startOverride` of 1 at every level. So
   heading, item, item, heading, item reads 1, 1, 2, 3, 4. A new warning, `part.absent`, names the part the package
   would have held where it is absent; `part.not_read` names an unreadable one. Either is raised once, at the first
   numbered paragraph.
   - **What changes here.** Today an absent numbering part gives no label, and no warning (28.1's table). Under the
     ruling, it reads as Word's default list. 28.2 item 2 then counts the paragraphs over that definition, built in
     memory and never written to the package, in place of "the numbering as for a package that lacks the part".
   - **Nothing committed moves.** None of the 586 committed documents holds a non-zero `w:numId` without a numbering
     part (measured 2026-11-04), so no golden or suite row changes. docx4j's A.8 fixture's `numbering` and
     `numbering-absent` expected texts would, at its recut.
3. **A relationships part that cannot be read** MAY refuse the load. One that doesn't refuse reads the relationships
   parsed before the error, raises `part.not_read` naming the relationships part with the count kept, and reads a part
   that only a lost relationship named as absent.
   - **Here.** The load refuses either relationships part, naming it (`PartUnmarshalException`, measured on
     `loadAndSave.docx` in 28.4). That conforms as it stands, and nothing changes.
   - **If the prefix is ever taken here,** the save needs one of two forms, as the portfolio's repair policy records:
     a save refused after such a load, or one copying the damaged relationships part and the unreached entries from
     the source. A save writes only the parts reachable through relationships.
   - **Taken 2026-11-10, CR-032** (Jason: "docx4j's reading", as docx4j 17.3.6 has it): the prefix read at every value of
     `repair`, `part.not_read` naming the relationships part with the count kept, and the first form, a save refused unless
     the load's `repair` is `'word'` or `'all'` or `checkLossOnSave` is off.

Still open in the WD: 0.72's (1), the caps chain's last link (Jason asks what the screen shows, not the text save),
and the one rule for every part that is not a story part. WD 0.80 (2026-11-04) rules the first: the chain ends at a
`default_language` option, `w:themeFontLang` struck (section 24.8). The settings part is then no longer consulted for the
caps language.

### 28.6 Implemented (2026-11-04)

Built as 28.2 has it, with 28.5's items 1 and 2 and D3's (c).

- **`PropertyResolver.create(pkg, { onUnreadable })`.** A styles or numbering part that cannot be read is left out, as for
  a package that lacks it, and reported to the callback. Without the option the resolver refuses the whole, as before.
- **`PackageTrees.readStylesAndNumbering`.** The package's own resolver where it can be built. Where it can't, the
  reading's own, built with `onUnreadable`, the parts it left out kept in `notRead`. `trees.resolver` is set only where
  the styles part was read, as for a package without one.
  - The package's resolver is never set from the reading's own. The content API still refuses (CR-001 section 26), and a
    part put right with `setXml` is read by the next reading.
  - Where the styles part cannot be read, the numbering's definitions are read directly (`readContents`) and counted by
    an `Emulator` of the reading's own (`trees.emulator`), which keeps nothing on the numbering part. An intact package
    is counted by the part's own emulator, as before.
- **Word's default list** (`PackageTrees.numberingFor`, 28.5 item 2). Where the numbering part is absent or cannot be
  read, a numbered paragraph is counted over one abstract definition of nine decimal levels (`w:start` 1, `w:lvlText`
  `%{level+1}.`). It has one instance per `w:numId` other than 0 that the document names: plain where a paragraph style's
  `w:numPr` names it, else with a `w:startOverride` of 1 at every level. It is built once, at the first numbered paragraph,
  from the factories, and is never written to the package. `part.absent` (`/word/numbering.xml`) or `part.not_read` is
  raised there, once.
- **The warnings.** `TextWarning.PART_NOT_READ` and `PART_ABSENT`: once a part, no address, the part's name the selector.
  Each is raised where the reading needs the part (D2):
  - **numbering:** at the first paragraph whose effective `w:numPr` names a `w:numId` other than 0, with labels on or
    off;
  - **styles:** at the first paragraph or table;
  - **settings:** on every reading, since `fields_update_on_open` reads it, and again where the even headers are
    decided;
  - **core, app or custom properties:** where the result's metadata is written (`metadata: true`), and for a core or app
    part wherever a binding names its store;
  - **a custom XML store:** where a plain-text control's binding names it.
- **D3 (c), the stores.** `readStores` leaves a store that cannot be read out of the resolver's candidates, keeping its
  part name by its store item ID (`unreadStoreOf`).
  - A binding naming such a store resolves by REQ-509's repair: to the store its XPath fits, else its surface.
  - `sdt.binding_differs` is raised as usual.
  - Measured on CR-020's `bind-plain-two-parts.docx` with `item1.xml` not well formed: B1 keeps `B1_STALE_SURFACE`, with
    no `sdt.binding_differs`, and B7 moves to part 2. With part 2 holding a `b1` of its own, B1 reads `B1_PART2` with
    `sdt.binding_differs`, as WD 0.69 has it.
  - On docx4j's `store-not-read.docx` this reading gives `STORE2_VALUE` three times and `STORE1_VALUE` none, as Word 365
    did (docx4j's `expected-tokens.tsv`, case 121). docx4j refuses that file at load.
  - The content API's `customXmlParts.load()` still throws for the whole collection: Jason's separate question, untouched.

**Held to Word.** docx4j's broken-part family (`e2af12b74`) was read under `profile: word-text`, and the plain text compared
line by line with Word 365's UTF-8 save of each file, once, not committed.
- **The lists:** `numbering`, `numbering-absent`, `numbering-order` and `numbering-order-absent` give Word's labels line
  for line, under the default list where the part is cut or absent.
- **The capitals:** the theme-language caps line is Word's `ISTANBUL_THEME` (section 24.8).
- **What differs, in every file, intact included:**
  - three property fields (TITLE, Company, Custom1), which Word updated on opening and which `fields: update` (phase 5a)
    would read;
  - the comments' form: Word's `[AA1]` markers and a comments section, against this package's CriticMarkup.

  Neither is this section's.

**D3 (a), Jason's question: can the comment extras change the text?** Measured on the 108 documents here that hold a
comments' extended part (76 with a reply, 22 with a resolved comment). Each was read in the accepted and markup views with
comments on, once with the part and once with its tree emptied:
- **plain text and Markdown:** 0 of 216 readings move. A reply is written after its parent at the parent's reference; with
  no parent it is written at its own reference, which Word puts next to its parent's, so the text comes out the same;
- **the block model:** 146 of 216 readings move (`TextComment.resolved`, `parentId`, `replies`).

The text model reads neither `commentsIds` nor `commentsExtensible` today. `dateUtc` would matter only under section 23.5's
date form, which is not built. The part stays passed over silently until (a) is ruled. The portfolio's recommendation
(WD 0.85) stands: `part.not_read` where comments are in scope, since the warning belongs to the reading, not the
serialization.

**Tests** (`text-model.test.mjs`, six, on 28.1's probe built in memory by `partProbe`):
- each of the three parts not well formed reads as that part absent, in the three views, with labels on and off, plus
  exactly one `part.not_read`; the absent numbering raises `part.absent`; the intact probe raises nothing; 28.1's two
  defects are gone;
- Word's default list on the interleaved paragraphs, the part absent or not well formed, with labels on and off; with the
  styles absent too, each direct `w:numId` restarts at its first paragraph;
- D2: no warning for a numbering part a document does not need; the settings on every reading; the styles at the first
  block only;
- the content API's refusal, the package's resolver unbuilt, a part put right read again, and a save after the readings
  copying every untouched part byte for byte, the unreadable one too;
- a core properties part not well formed, under `metadata` and behind a binding to the core title, one warning;
- D3 (c) on `bind-plain-two-parts.docx`, as measured above.

npm run typecheck passes, and npm test passes 1,785 of 1,785. No golden and no suite row moved: none holds an unreadable
part or a numbered paragraph without a numbering part.

## 29. One setting for comments (WD 0.91, docx4j-python CR-035; implemented 2026-11-06)

Comments could be turned on in two places, `comments: true` (REQ-504) and `include: comments` (REQ-501), and either was enough. `word-text` set both, so
`{ profile: 'word-text', comments: false }` still gave comments: measured here on 2026-11-05 and again before this change. Jason, in the python session: "why do
we have both comments: true and include: comments? could we have just a single setting?", then "yes". WD 0.91 took it, and it was in the portfolio's working
copy, uncommitted, when this was built. Here at Jason's "implement the comments change".

### 29.1 What changed

In `src/model/text/TextOptions.mts`, on python CR-035's design:

- `comments` is the only state. `include` never holds comments, and `toMap().include` never lists them. `includes` still does where `comments` is true, since it answers which stories are in scope.
- `word-text` is `include: headers,footers`, `comments: true`, as REQ-1002 has it. A plain `word-text` read gives the same text, and a caller's `comments: false` now holds, before or after the profile.
- `include` no longer speaks for comments, so a later `include` leaves them as they were.
- `include: comments`, released in 0.6.0, stays as a deprecated spelling of `comments: true`, in every form `include` takes. It's the caller's option, as `comments: true` is.
- One `TextOptions.of` call saying `comments: false` with an `include` naming comments is refused (`TextOptionError`, `invalid`, REQ-504). Sequential calls aren't a contradiction: the last one stands.

The extractor needed no change: it reads `options.comments`.

### 29.2 Differences

- **The notice.** Python raises a `DeprecationWarning`. Here it's one `log.warn` a process: a string value can't carry `@deprecated`, and nothing outside `./node` may import a builtin.
- **docx4j.** Its `WORD_TEXT_VALUES` still names comments under `include`, so the preset's oracle here is the WD. No golden moves: `TextHarness`'s `everything` reading states `include: comments` beside `comments: true`, and goes through the old spelling.
- **A saved map.** 0.6.0's `toMap()` after `include: comments` reports `comments: false` beside it, the two held apart. Such a saved map is the shape the refusal refuses, and the message names the fix. Python's `to_dict()` gives the same shape, measured there, and its CR-035 now recommends refusing with a message naming the fix, as here (`917d1e2`; its Q1 to Q4 still open).

### 29.3 Tests

`test/text-options-comments.test.mjs`: python's contract table as options and as text on the suite's `extraction-probe.docx`, every route to `comments: false`, the old spelling in every form, the refusal, a later `include`, the notice once, the preset, and round trips.

npm run typecheck passes, and npm test passes 1,806 of 1,806. No golden and no suite row moved.

## 30. The suite at docx4j 17.3.7 (CR-036 phase 0, 2026-11-30)

CR-036 phase 0 copied the suite from the docx4j 17.3.7 tag (`6bd641973`), as section 24.7 said the next copy would
(Jason: "start CR-036 phase 0"). CR-036 section 5.1 and `test/text-extraction/README.md` say what the copy brings. Here
is what it means for this CR. Nothing in `src/` changed.

- **`phase0/`.** 1,812 rows, against 1,772:
  - **Case 85.** The picture whose only text is drawn: its six `alt_text` rows pass (REQ-514).
  - **Cases 83 and 84.** The two embedded PDFs pend on REQ-512, phase 5c's (`embedded: true` is refused, section 22).
  - **The HTML reader's second set of goldens.** Twelve rows, scenario `html reader present`, pend: this package has
    no HTML reader. The goldens test compares only the default set, as before.

  801 rows pass and 1,011 pend, no claimed row among them.
- **`broken-part/` and `compact/`.** These are two directories with tables of their own, which docx4j's `BrokenPartTest`
  and `CompactProbeTest` run through `ExtractionConformance`. Here the runner gives docx4j's rows in docx4j's order, and
  every claimed row passes.

  | Directory | Rows | Pass | Pend | docx4j |
  |---|---|---|---|---|
  | `broken-part/` | 1,317 | 456 | 861 | 1,191 and 126 |
  | `compact/` | 216 | 189 | 27 | 213 and 3 |

  What pends waits on:
  - REQ-506, phase 5a's field reading;
  - REQ-511 to REQ-513 and REQ-604;
  - in `broken-part/`, the labels the table gives in place of a REQ id. docx4j's `TextsAdapter` claims five of them
    since 17.3.6: `WD 0.69 (c)` and `WD 0.73 (rels)` (its CR-075 phases 2 and 4), and `WD 0.72 (4)` and the defects
    `(d)` and `(e)` (a property field over an absent part, its CR-067 section 16). It doesn't claim `WD 0.72 (2)` (Word's
    default list) or `(3)` (a styles part cut late).

  None is claimed here. Whether CR-032, the port of CR-075 D5 and D6, answers the CR-075 labels is not measured. The
  test pins both counts, so a row that moves fails it.
- **`part-not-read/`.** This is the fixture section 28.5 said would be copied as the companion when it landed. Its
  table, `expected-warnings.tsv` (24 rows, a reading's `part.not_read` warnings per view), is read by docx4j's
  `PartNotReadTest` and not by the runner. It is not run here yet. Section 28's own tests build their probe in memory.
- **The agreement test.** 82 text-extraction documents, against 38. Docx4j's five refused files are left out
  (`ViewAgreementTest`'s `REFUSED`). Eight files whose styles or numbering part cannot be read are `refused`: the
  content API refuses the copy (CR-001 section 26, kept by section 28), so the resolved copy can't be made. They are
  pinned by name:
  - `broken-part-numbering`, `-numbering-order`, `-numbering-unneeded`, `-styles`, `-styles-invalid` and
    `-styles-late`;
  - `part-not-read-numbering` and `part-not-read-styles`.

  docx4j's `acceptAllRevisions` reads them, so its agreement test compares them. The other 74 agree, with the 174
  revisions fixtures.
- **The text goldens.** The 49 new documents have no golden. `text-parity.test.mjs` compares the goldens it finds, so
  they are cut at the next hand-run of `TextHarness` over `../text-extraction`, which also meets the files docx4j
  refuses.

**For Jason:**
1. Port `PartNotReadTest`, and measure which of docx4j's 17.3.6 labels this package answers, so it can claim them.
2. Should resolve-all read a package whose styles or numbering part cannot be read, as the text model does, rather
   than refuse it? That would let the agreement test compare the eight.

Both decided by Jason on 2026-12-01 ("port docx4j's PartNotReadTest and measure which of its new labels this package
already answers; accept-all should read a package with an unreadable styles or numbering part", then "go"): section 31.

## 31. `PartNotReadTest` ported, three labels claimed, resolve-all past an unreadable styles or numbering part (2026-12-01)

Section 30's two items, as Jason decided them. Before building, the three were measured in a scratch copy of the runner,
and the downsides were put to him: two answers to whether such a document opens, Reject's list-indent rule, no repair,
and no Word run to hold resolution to (section 31.4).

### 31.1 Resolve-all reads a package whose styles or numbering part cannot be read

`acceptAllRevisions` and `rejectAllRevisions` now resolve such a package, as docx4j's do. The content API refuses
the package (CR-001 section 26), because the package's `PropertyResolver` can't be built. Resolving a change reads no
style, though: run with no resolver, all 32 of the agreement test's comparisons on the eight files agreed, and each save
was written.

- **How.** `PropertyResolver`'s refusal is recognised by `unreadablePartOf(e)`. It names `styles` or `numbering` for an
  error `readOrRefuse` threw, and nothing for any other error; the error object is unchanged, since a `WeakMap` records
  it.
- **The bodies.** `resolveEveryStory` takes each story's body through `resolvableBody`. That is `getBody()`; where
  `getBody()` throws that refusal, it is the part's body read without the resolver, with the glossary's entries loaded,
  as `getBody()` would load them.
- **Reject's list-indent rule.** The rule compares a list paragraph's recorded indent with its level's (CR-002 section
  29, `dropLevelIndent`). So `resolvableBody` reads the numbering definitions where that part can be read. Where only
  the styles part is broken, the rule applies as before. Where the numbering part is the broken one, there is nothing to
  compare with, and the recorded indent comes back. That is the rule's existing fallback for a numbering part not read.
- **What it doesn't change.** Only that refusal is read past. A main part that cannot be read still fails resolve-all.
  A package whose resolver builds takes the same route as before. `getAllTrackedChanges` still refuses such a package,
  since the views it returns read formatting. So do `getBody()`, `getPropertyResolver()`, `getNumberingEmulator()`
  and the shim. The package keeps no resolver.
- **The save.** The broken part was never read into the tree, so a save copies it as it was, byte for byte. Word still
  offers its repair on opening the file. That matches docx4j (its CR-065 D1) and this package's CR-025.

The agreement runner loses section 30's `refused` outcome. The eight files are compared in all four readings, and they
agree: 82 text-extraction documents and the 174 revisions fixtures, with no difference.

### 31.2 `PartNotReadTest`

docx4j's test at 17.3.7 is mirrored in `test/part-not-read.test.mjs`, on `part-not-read/` as copied at CR-036 phase 0.
Its options are docx4j's: `list_labels: true` and `small_caps: upper`.

| docx4j's test | Here |
|---|---|
| `eachFixtureReadsAsExpected` (24 rows) | Every row's warnings are docx4j's. 18 texts are docx4j's. The other six, `numbering` and `numbering-absent` in each view, are docx4j's but for the labels (below) |
| `aPartThatCannotBeReadReadsAsAPartThatIsAbsent` | As docx4j: each part not well formed reads as that part absent, in every view, with one `part.not_read` naming it |
| `theEmulatorCountsDirectNumberingWithoutReadableStyles` | The text model gives the two directly numbered paragraphs `1.` and `2.`, and the one numbered by its lost style nothing. A departure: the package's own emulator is the content API's, so `getNumberingEmulator()` refuses the package (CR-001 section 26), and the test pins that |
| `theUnreadablePartIsKept` | As docx4j, and for the numbering and settings parts too |
| `insideAnEmbeddedDocumentTheWarningNamesItsPart` | Pending: `embedded: true` is refused (REQ-512, phase 5d), and the test pins the refusal |

**The six labelled rows.** With the numbering part absent or not well formed, this package writes Word's default list
(section 28.5, WD 0.76). The four numbered paragraphs read `1.`, `2.`, `1.`, `2.`: the two numbered by their style
under one instance, the two numbered directly under another. That is how Word 365 read `broken-part/`'s numbering files
(that directory's README), and it is `broken-part/`'s `WD 0.72 (2)`, whose 54 rows pass here (section 31.3).

docx4j's expected texts for these six have no labels. docx4j's own README for the fixture says the numbering-absent
reading supplies Word's default list (its `part.absent` sentence), and `broken-part/` marks the same rule as one docx4j
doesn't yet meet. So the expected texts are docx4j's reading, not Word's. The test pins the difference: each of the six
is docx4j's text once the labels are taken out, and the labels are those four. The finding goes to docx4j through the
portfolio.

### 31.3 Three labels claimed

The adapter (`adapter.mjs`) claims three of `broken-part/`'s labels. Each row's outcome was measured with every label
claimed. Half of each label's rows are the token counts in Word's own save, whose scenario includes `fields: update`, so
they also need REQ-506 (phase 5a) and stay pending whatever is claimed:

| Label | Rows | Here | docx4j's adapter |
|---|---|---|---|
| `WD 0.69 (c)`, a custom XML store that cannot be read | 42 | 21 pass (section 28's D3 (c)); 21 also need REQ-506 | claims it |
| `WD 0.73 (rels)`, a relationships part read short | 66 | 33 pass (CR-032); 33 also need REQ-506 | claims it |
| `WD 0.72 (2)`, Word's default list | 108 | 54 pass (section 28.5); 54 also need REQ-506 | doesn't |
| `WD 0.72 (3)`, a styles part cut late | 18 | 9 fail: read as absent, as docx4j reads it, where Word keeps the styles before the break; 9 also need REQ-506 | doesn't |
| `WD 0.72 (4)`, defects `(d)` and `(e)` | 24, 36 and 42; 90 rows, 12 of them under both `(4)` and `(d)` | every row also needs REQ-506, which this package doesn't do, so nothing is measured | claims them |

The first three are claimed. `broken-part/` goes from 456 passing and 861 pending to 564 and 753, and every pending row
still waits on a statement not claimed. `compact/`, `phase0/` and `dpp/` hold none of these labels, so they don't move.

### 31.4 The downsides, as put to Jason

1. **Two answers to whether the document opens.** Resolve-all reads it, and so does the text model (section 28).
   Everything else refuses it with section 26's message, which is unchanged. `acceptAllRevisions()` then `save()` works,
   and `getBody()` still throws. README's tracked-changes section says so.
2. **Reject's list-indent rule needs the numbering part** (section 31.1). Where that part is the broken one, a rejected
   formatting change on a list paragraph gets its recorded indent back. None of the eight files has such a change. What
   Word does here is unmeasured: Word opens these files only after repairing them ("Lists", "Styles").
3. **No repair.** The save copies the broken part as it was.
4. **Nothing in Word to hold resolution to on these files.** The agreement test compares two readers of this package.
   The risk is low, since resolution reads no style.

None reaches a package whose resolver builds.

### 31.5 Tests

- `part-not-read.test.mjs` (eight tests):
  - section 31.2's five, mirrored from docx4j;
  - resolve-all on the styles and numbering files: two changes each, nothing tracked left, the content API and the
    listing still refusing, no resolver kept, the broken part's bytes saved, and the saved text the walk's view's;
  - a main part that cannot be read still failing resolve-all;
  - Reject's list-indent rule on check 18's `revisions-word15.docx`, with its styles part cut and with its numbering
    part cut, as docx4j's `build_part_not_read.py` cuts a part.
- `text-extraction.test.mjs`: the agreement test compares every fixture (`compared` is four per fixture, and no
  difference), and `broken-part/` is pinned at 564 and 753.

## 32. A table cell's run properties in its table context, docx4j 99112e16c (2026-12-01)

docx4j's CR-050 phase 6 (`99112e16c`, on `VERSION_17_3_8`, unreleased) made its text model read a cell in the cell's
table context. Jason there: "pass the cell context". Jason here: "go ahead, follow 99112e16c". The text model resolved
its runs through the `PropertyResolver` but passed no table context. So a table style's run properties, its conditional
formats among them, played no part in its hidden text, capitals, vertical alignment or formatting. The content API
passes the context (CR-007), and so did docx4j's PDF and HTML output. The inspector's half is CR-036 section 5.4.

- **Built**, as docx4j's `Extractor`:
  - each story's walk keeps the table cell it is in (`CellFrame`: the table, its `TableContext` built once when a
    paragraph first asks, the row and the cell);
  - each paragraph's `CellContext` (`TableContext.forParagraph`) goes to `getEffectiveRPr(rPr, pPr, cellContext)` for
    its hidden runs and run formatting, and to `getEffectiveParagraphMarkRPr(pPr, cellContext)` for its mark;
  - the style cache is used outside tables only;
  - a text box, note or comment in a cell is a story of its own, outside the table (as `cellContextOf` reads it).

  A table style's bold is still not marked as a run's formatting, since it is the paragraph's too (formatting beyond
  the paragraph's, phase 3).
- **Not changed:** `Paragraph.text`'s hidden rule (`hiddenRunsOf`, Office JS's text, check 48b), which still leaves a
  table style's `w:vanish` out. What Office JS does with one is not measured, and `officeOffset` is an offset into
  `Paragraph.text` either way.
- **Tests:**
  - `table-context-text.test.mjs` mirrors docx4j's `TableContextTextTest` (4): a header row hidden by the table style's
    first-row format, capitals from a table style, the table style's and the paragraph style's `w:vanish` cancelling, and
    a text box in a cell outside the table;
  - `toggle-w1.test.mjs` holds the text model's hidden runs to Word's 24 readings (CR-036 section 5.4); before this
    section, T09 to T12 came out inverted;
  - each of these fails on the code before this section.
- **What moves**, over every `.docx`, `.docm` and `.dotx` under `test/` that loads (1,479): the plain text of three
  documents, in each reading:
  - `toggle-w1/tg1-styles.docx`, now Word's;
  - the two text goldens of `fixtures/parity/tables-conditions.docx` and `tables-conditions-mode12.docx`, cut from the
    17.3.6 release. Their table style `Base`, which `Full` is based on, has a `lastCol` conditional format with `w:caps`,
    so the last column of every table whose look turns `lastColumn` on prints in capitals: T01 `A R0C4` to `A R4C4`, T02,
    T05, and T09's `I R1C2-3` and `I R3C0-3`. T03, with no `w:tblLook`, is unchanged.

  docx4j-76 ran docx4j's text model at `9296d18b0` on the two files: its plain text is this package's, byte for byte, and
  against docx4j before the cell context (`e10905fda`) it differs in exactly those lines. Nothing else in either file
  moves.
- **The two goldens.** Every text golden is cut from the 17.3.6 release (CR-001 section 27), and 17.3.8 is not released.
  The choice put to Jason: (a) recut the two from `9296d18b0` now, or (b) set the moved tables aside until the 17.3.8
  release. **Decided (b)** (Jason, 2026-12-01: "decisions 1 and 2 as recommended"). `text-parity.test.mjs`'s `PENDING`
  sets aside eight tables of each file, whole, under a new flag, `cellContext`:
  - `body/1`, `body/3`, `body/9`, `body/13` and `body/17` hold `Base`'s `lastCol` capitals;
  - `body/5`, `body/15` and `body/19` differ only in the block model, where `Full`'s `firstRow` `w:smallCaps` reaches the
    header row; the plain text writes small capitals as stored.

  Like the other flags, it must still differ, so the recut fails it and the entry goes. docx4j-76's comparison covered
  the plain text, not the block model's `smallCaps` flags, which the recut will hold.

### 32.1 Check 82: what Office JS's text does with a table style's `w:vanish` (staged 2026-12-01)

Jason: "can we measure what Office JS does there?". Built as the portfolio's Word bridge round `core-ts-table-vanish`
(`test/check82/`: `build.mjs`, `check82.html`, `check82-script.js`, and the template `82-table-vanish.docx`, which the
build writes byte for byte). It is staged in `bridge/staging/` and sent to the portfolio, and runs on Jason's word, since
its check jobs carry code.
- **`82a` and `82b`:** the check on toggle-w1's two probes, unchanged. Word has already answered what it draws for them
  (CR-036 section 5.4).
- **`82c`:** the check on the new template:
  - controls: a plain token, and one hidden directly (a control for the hidden rule only: check 48b found
    `Paragraph.text` never holds hidden text, shown or not, so it doesn't show the view);
  - a table style's own `w:vanish`;
  - a `firstRow` conditional `w:vanish`, with the look's `firstRow` on, off and absent;
  - that conditional together with a hiding paragraph style, with a hiding character style, and under a direct
    `w:vanish w:val="0"`;
  - an unstyled table nested in a hiding one;
  - a `firstRow` conditional `w:caps`.
- **`82d`:** a save of the new template to PDF and UTF-8 text, no code: what Word draws for the conditional cases.
- **What the script reads,** each in its own `try`, writing nothing: every paragraph's `text` and `tableNestingLevel`,
  `Body.text`, each token's `search` hits and the first hit's `font.hidden`, every table's `values` and `nestingLevel`, and
  `activeWindow.view.showHiddenText`.

Through this package's Word shim it runs on all three inputs; the shim lacks `Font.hidden`, `Table.nestingLevel` and the
view, each reported as an error entry. On toggle-w1 the shim's `Paragraph.text` reverses Word's display in the four table
cases: it hides T09 and T11, which Word shows, and shows T10 and T12, which Word hides, since its hidden rule leaves the
table style out. Whether Office JS's text does the same is what the round answers.

**Word's answer** (bridge `958f35f`, Word 365 16.0.20326.20318, 2026-12-01 12:49 to 12:51, to-vm 612). All six jobs, the
control pair included, were silent and complete, and the three checks answered with no error. Word's results are in
`test/check82/`, copied unedited with a SHA-1 manifest.
- **Office JS's `Paragraph.text` follows Word's display in every case, the table style included.** It is the
  resolver's full reading, the table style a level beneath the paragraph style and the toggles combined:
  - toggle-w1's T09 and T11 shown, T10 and T12 hidden, as Word draws them;
  - a table style's own `w:vanish` hides (X03);
  - a `firstRow` conditional hides the header row with the look's `firstRow` on (X04a) or the look absent (X11a, Word's
    `04A0`), not with it off (X05a), and never a body row;
  - the conditional cancels against a hiding paragraph style (X06a) or character style (X07a); a direct
    `w:vanish w:val="0"` shows (X08a);
  - an unstyled table nested in a hiding one shows (X09b), the outer cell's own text around it hidden (X09a, X09c);
  - `Paragraph.text` keeps the stored case under a conditional `w:caps` (x10a), where the PDF draws capitals.
- **The PDF** draws the same tokens as `Paragraph.text`, case for case, so Office JS's text is what Word shows.
- **The text model** (section 32) agrees with both on every case of the three files, in Word's drawn casing
  (`check82.test.mjs`).
- **This package's `Paragraph.text` does not.** `hiddenRunsOf` leaves the table style out, so its answer differs from
  Word's in 11 cases: T09 to T12, X03, X04a, X06a, X07a, X09a, X09c and X11a. Each is pinned in `check82.test.mjs`.
- **Search, and the bridge's view:**
  - `search` found every hidden token, once each, where this package's search finds none.
  - The bridge's Word shows hidden text. The VM read it from the registry (its 583, nothing changed): `ShowHiddenText` 1
    under `HKCU\Software\Microsoft\Office\16.0\Word\Options`, with `ShowAllFormatting` and the other marks on too.
    `view.showHiddenText` came back empty in the check, and the VM can't say why.
  - So the search hits are check 48b's view B, hidden text shown, where Word's search finds a hidden word. They say
    nothing about Word's default view, which this package follows (section 6.2). Nothing here contradicts 48b.
  - `Paragraph.text` never holds hidden text, shown or not (check 48b), so its answers above stand in either view.
  - A later bridge check whose answer depends on the view must set it, or say it ran with hidden text shown.
  - Word's UTF-8 text save keeps hidden text, so it says nothing about visibility.

**For Jason:**
- (a) Give `Paragraph.text`'s hidden rule (`hiddenRunsOf`) the cell context, so `Paragraph.text`, `Body.text`, `Range`,
  `search` and every edit's offsets read a table style's `w:vanish` as Word does. Building a table's context per
  paragraph is quadratic in a large table, so it would be built only where the table's style states `w:vanish` anywhere,
  its conditional formats included. Recommended. It changes offsets the editor counts in such a paragraph, so the editor
  is told before a release.
- (b) Keep Office JS's text as it is, a known difference.

**Decided (a)** (Jason, 2026-12-01: "decisions 1 and 2 as recommended"); built in section 32.2.


### 32.2 `Paragraph.text`'s hidden rule takes the table style (2026-12-01)

Section 32.1's (a), decided by Jason the same day ("decisions 1 and 2 as recommended").
- **The rule.** `hiddenRunsOf` decides a run with no `w:vanish` of its own by its styles. In a table cell whose table
  style states `w:vanish`, in its own `w:rPr` or a conditional format's, it asks the new `PropertyResolver.vanishedInCell(p)`:
  - the table style is a level beneath the paragraph style, and the toggles combine, through `getEffectiveRPr` with the
    paragraph's `CellContext`;
  - it is answered once per paragraph and character style.

  Everywhere else `isVanishedByStyles` answers, as before.
- **The cost.** `vanishedInCell` finds the cell through the `PARENT` pointers (`enclosingCellOf`, as `cellContextOf`).
  It builds the table's context, a walk of its rows, only where the table style states `w:vanish`; whether one does is
  cached per style. So a table whose style hides nothing costs one walk up the pointers a paragraph.
- **Where it reaches.** `hiddenRunsOf` is the one rule `segmentsOf` reads, so it reaches every reader and editor:
  - `Paragraph.text`, `Body.text`, `Range` and `search`;
  - every edit's offsets;
  - the text model's `officeOffset` (`officeSpans`).

  A text box in a cell takes none of the table's formatting, as before.
- **Check 82, held to Word:** `check82.test.mjs` runs the check's own script through the Word shim. `Paragraph.text` is
  Word's in every case of the three files, the 11 that differed included.
- **Found on the way, not changed here:** `Table.values` agrees with Word's but in a cell holding a nested table. Word
  writes the nested table's end as `\t\t` and this package as `\r\n` (X09). It is pinned in the same test. It is the
  content API's, CR-002, and isn't measured beyond this one cell.
- **For the editor:** in a paragraph of such a cell, `Paragraph.text` and its offsets now leave out what Word hides.

## 33. List labels by default, struck text marked, and each view's own formatting: docx4j `0a0b8e703` (2026-12-29)

The port of docx4j `0a0b8e703` (its CR-046 section 12, for 17.3.10), which implements WD 0.111 and 0.112 (portfolio
`f090573`, approved by Jason). Jason ordered it here on 2026-12-29 ("yes", to "shall I start on the text output changes
and the two tracked-changes fixes?"). docx4j-python's CR-052 is the same work.

**The default text output changes**, so a release's notes must say so:
- a list item's number or bullet starts its line, in plain text and in Markdown;
- text struck through by hand stands between `~~` in plain text, as it did in Markdown.

`{ list_labels: false, struck: 'asis' }` gives the earlier plain text. `TextBlock.text` and `TextRun.text` hold neither,
so a caller who finds or compares text by the block model sees no change.

### 33.1 List labels (REQ-510)

- **`list_labels` is true by default**, under the `word-text` profile too.
- **What follows a label** is the level's `w:suff`: a tab, a space or nothing. A level with no text and no picture has
  no label.
- **A font bullet is written `•`.** `isFontBullet` is docx4j's rule:
  - a character in a private-use area, whatever its font;
  - any character of a symbol font (`w:ascii`, else `w:hAnsi`; trimmed, in any case);
  - the `o` in Courier New of Word's second level;
  - a level with a `w:lvlPicBulletId`.

  Any other bullet (a dash, a box) is ordinary text and stands as it is. A number's label is never a font bullet.
- **The level is the instance's, its `w:lvlOverride` applied**, for the font, the picture and `w:suff`, as REQ-510 says.
  docx4j `0a0b8e703` read the abstract definition's. Reported on 2026-12-29 and fixed in its working tree the same day.
- **The content API is unchanged**: `ListItem.listString` and `body.listLabels()` give the level's own character.

### 33.2 Struck text (REQ-712, REQ-703, REQ-710)

- **`TextRun.struck`** is new: `w:strike` or `w:dstrike` as it takes effect, the paragraph's style included. `strike` is
  still what a run adds to its style.
- **The option `struck`** is `mark` (the default) or `asis`; `word-text` has `asis`. It governs plain text only.
- **Where the marks go.** One pair stands round each stretch of struck text on a line, whatever else differs within it,
  with the white space at its ends outside. Struck text that is all white space has none. An equation is never inside a
  pair. In the `markup` view a pair is inside the revision's braces, and a label outside them.
- **Markdown follows the same rules** (`InlineSink`, rewritten as docx4j's). Raised or lowered text that is the whole of a
  struck stretch has its tag outside, `C<sub>~~x~~</sub>`, and as part of one inside, `~~C<sub>x</sub>~~`.
- **A struck code span that is all white space** has no marks and ends the pair it stands in. docx4j `0a0b8e703` marked
  it. Reported and fixed there with 33.1's.
- **The inspector:** `text.formatting_join` is `info` for plain text where `~~` stands at every boundary of the join, and
  stays `unseen` under `struck: asis`.

### 33.3 Each view's own formatting (REQ-408, REQ-510, REQ-406)

Two faults, both here until now:
- **The original view read current formatting.** Text struck, hidden or capitalised with tracking on read so in the
  original view too, and a paragraph had its current style, list and indent. It now reads what `w:rPrChange` and
  `w:pPrChange` recorded, as Reject All leaves it: `rejectedPPr` and `restoredPPr`, the resolution's own rules, applied to
  a copy, so a reading changes nothing in the tree.
- **Text joined to the next paragraph kept its own style.** Where a view leaves a paragraph mark out, the text now reads
  under the style of the paragraph it joins, as Word shows it.

`Paragraph.getText({ view: 'original' })` follows the first for hidden text. `Paragraph.text` and `search` don't move:
they read the accepted view.

### 33.4 How it was checked

- **The views against the resolved copies.** The agreement test now compares the Markdown and the blocks as well as the
  plain text, with labels on, over its 256 files. One difference is left, in both scopes: table C23 of
  `cr043-tracked.docx`, in Markdown. Reject All merges the grid columns no cell needs, as Word does, so the resolved copy
  has two columns where the view has four. docx4j-python names the same one. Before this section the original view
  differed on 65 files in plain text, 80 in Markdown and 82 in blocks, and the accepted view on two.
- **Against docx4j `0a0b8e703`**, its own classes run on 450 documents (1,772 readings): the struck flags agree on all.
  Plain text differs in 30 files and Markdown in 37, each a gap known before: equations (phase 5b), charts (5c), Word's
  default list where the numbering part is absent or unreadable (section 28.5), misplaced content, a part name that isn't
  ASCII, and how an SVG is serialised.
- **On 60 random documents** of strikes, styles, lists, revisions, joins and recorded formatting (240 readings): no
  difference, from docx4j or between a view and its resolved copy.
- **`test/labels-and-struck.test.mjs`** mirrors docx4j's `ListLabelsAndStruckTest` and `OriginalFormattingTest` and adds
  this package's cases. The code was broken in 35 ways, one at a time: the tests notice 34, and the last is a guard kept
  from docx4j that no document can reach, since an equation's run is never flagged as struck.

### 33.5 The text goldens, cut again

`test/golden/text/` was cut from docx4j 17.3.6, whose defaults these were not. It is now cut from `0a0b8e703`, a commit on
`VERSION_17_3_10` that no release has yet, built in a scratch folder (jar SHA-256 `e2a27a0e4b681ae3`), by `TextHarness`
version 3, which records a run's `struck`.
- **The same 338 documents.** The 49 that the suite's copy at 17.3.7 added have none (`NO_GOLDEN`): the suite's own tables
  hold them, and 14 of them don't compare as they stand (a document docx4j refuses, Word's default list, a field, an
  equation).
- **What moved besides labels and marks:** the original view in 84 documents (33.3), the accepted view in
  `17-text-left.docx` (a label an emptied paragraph no longer has), and the table context in the two
  `tables-conditions` documents, which section 32 had set aside until docx4j's answers held it. That set-aside is gone.
- **`isStruck()` is called by name**, so `test/java` still compiles against the release `pom.xml` resolves; `TextHarness`
  itself refuses a docx4j without it.

The other goldens are untouched.

### 33.6 Open

- **The count in the `markup` view.** A numbered paragraph whose mark is tracked as deleted still advances the count here
  and in docx4j. WD 0.64 says it must not: it shows the label the counter stands at, and the next takes the number the
  accepted view gives it. This is an old finding against all three packages, but the labels now show by default. Settled
  by section 35.
- **The inspector's `text.hidden`** reads the current formatting, whatever the view, as docx4j's does.

## 34. List labels: a deleted paragraph takes no number, and labels in Markdown table cells (2026-12-29)

Two corrections after section 33. Jason, 2026-12-29: "do the 2 fixes and run the Office JS script jobs, but do not release
0.10.0".

### 34.1 `Body.listLabels()` and `ListItem.listString`

**The fault.** A numbered paragraph whose mark is tracked as deleted advanced the count, so every number after it was one too
high. This is the content API's, not the text model's, and it follows Office JS's `listItem.listString`.

**Word's answer.** The round `core-ts-delcount-labels` (29 December 2026, Word 16.0.20326.20440, four jobs, all silent and
complete) read every paragraph's `listItem` in docx4j-ce's four documents: deleted items first, last, together and between
live ones, inserted ones, two levels, a move, restarts, and headings numbered by their style. Word showed All Markup, Final,
before and after.
- **A paragraph whose own mark holds `w:del` or `w:moveFrom` isn't counted.** Every other one, an inserted one included, has
  the number it has once the changes are accepted.
- **Its own label is its level's first number**, wherever it stands, with `siblingIndex` 0: after two live items, three
  deleted ones are each "1.", and a deleted (c) is "(a)".

**The rule here** is the same: such a paragraph is counted in a `NumberingState` of its own, so nothing after it moves.
All 86 list paragraphs of the four documents now have Word's `listString`, `level` and `siblingIndex`, and all 79 labels of
docx4j's clause-numbers probe (its CR-074 phase 0, `ListFormat.ListString`) are Word's, where 77 were.

**Not what was built first.** From the probe's one deleted paragraph, "1." after a "1.", the label was taken to be the number
the list stands at (WD 0.64's sentence). The round shows it isn't.

**Unmeasured:** a list that starts at another number than 1, read here as its own start; and a deleted paragraph of a deeper
level whose live parent is past 1, whose `listString` here has the parent's first number too ("1.1", where "2.1" is as likely).

**Seen on the way:** `getRange().getTrackedChanges()` on one paragraph gave a change for only 12 of the 42 paragraphs whose
mark is deleted, moved or inserted. It is Word's own behaviour (16.0.20326.20440), every revision having an id of its own, so
an add-in can't rely on it to tell which paragraph is deleted. `getReviewedText` tells it for every one.

### 34.2 A list label in a Markdown table cell (REQ-510)

GFM has no list in a table cell, and Markdown left the label out there, though plain text has it. A list that ran through a
table read 1, then 3. Found by docx4j-python, fixed in docx4j as `c76369b03`, mirrored here:
- a numbered or bulleted paragraph in a cell has its label at its start, `|2. Bolt|`, the tab after it written as a space;
- one with no text of its own is its label alone, `|1. |Bolt|`;
- a header of two rows keeps such a cell, `|Part / 1. |`. That last is in docx4j's working tree, not in `c76369b03`.

**Checked against docx4j `c76369b03`,** its changed classes run on 388 documents: the Markdown differs only by the gaps
section 33.4 names and by docx4j's CR-072 (section 27 here), which moves three.

### 34.3 Not changed here: the `markup` view's count (section 35)

The text model's `markup` view, plain text and Markdown, still counts a deleted paragraph with the rest. Its measure is the
printed page, which isn't `listString`. docx4j-ce's rounds delcount-w1 and -w2 (2026-12-29) have Word keep two counts there:
- a paragraph whose mark is deleted or moved away has its number in the original;
- any other has its number once the changes are accepted. Where the two differ Word prints both, the old one struck.

Word shows the same on screen. Jason looked at a document made for it on 29 December 2026, All Markup with revisions inline,
and every number was as predicted: three deleted items in a row, an inserted one before a deleted one, and two shapes the rounds
didn't have, a list starting at 5 (5. 6. then 7. struck and 6.) and a deleted sub-item under item 2 (2.1. 2.2. then 2.3. struck
and 2.2.).

So a live, deleted, live, deleted, deleted, live list prints 1. 2. 2. 4. 5. 3. That contradicts WD 0.64's sentence, which WD
0.113 replaces. Section 35 is the port.

## 35. The `markup` view's numbers: a deleted paragraph's in the original, any other's accepted: docx4j `b07c6ff2e` (2026-12-29)

Jason, 2026-12-29: "yes", to "Shall I make this change to the markup view now?". The rule is REQ-510's as WD 0.113 has it
(portfolio `dcc85cb`, approved by Jason), and docx4j's `Emulator.getShownNumber`, for its 17.3.10.

### 35.1 The rule

In the `markup` view, plain text, Markdown and the block model:
- **a paragraph whose mark is deleted or moved away** has its number in the original;
- **any other** has its number once the changes are accepted. Word prints its old number too, struck, where the two differ.
  Only the new one is written, as docx4j writes it;
- **a deleted paragraph that had no number in the original** (its numbering tracked as added) has none, unless what it was
  given is a bullet;
- **one both inserted and deleted** is in neither document: it moves neither count, and shows the number it would have had in
  the original. Unmeasured, as docx4j has it.

All of them were counted together, so every number after a deleted paragraph was too high. The accepted and original views, and
the content API's labels (section 34), don't change.

`Emulator.getShownNumber(pPr, state)` counts both. `NumberingState.original` is made at the first tracked change that parts the
two counts, so a story without one costs nothing more.

### 35.2 How it was checked

- **Word's printed pages.** docx4j-ce's round delcount-w1 printed four documents with all markup inline, 86 numbers. 83 are as
  Word prints them, the struck old number included. The other three are 35.3's first departure.
- **Word's screen.** Jason's document of section 34.3, 18 numbers, is a test: each item's text says its number.
- **docx4j `b07c6ff2e`,** its changed classes run on 388 documents and on those five: the text, the Markdown and the labels are
  the same but for the gaps of section 33.4 and docx4j's CR-072.
- **The text goldens.** One moves, `17-text-left`, in its `markup` reading, "3." to "1.". That one is cut again from
  `b07c6ff2e` (section 33.5's scratch build with its changed classes, jar SHA-256 `50f905e0fee6efec`).

### 35.3 Where it departs

- **From Word:** deleted items directly one after another in a list with a `w:startOverride` print 1, 1, 1; here, as in docx4j,
  they are 1, 2, 3. docx4j-ce found that following it took two real redlines further from Word's page.
- **From REQ-510's words:** Accept All keeps some paragraphs whose mark is deleted. A table cell's last one stays, numbered, and
  text left before a content control takes the properties of the control's first paragraph. The live count skips every deleted
  mark, so in `17-text-left` it gives "1." where the accepted view has "3.". docx4j does the same. What Word prints there is
  unmeasured, and docx4j-ce has it down for its next round.

## 36. Phase 5, the parts nothing blocks: fields, equations, SmartArt and chunks (2026-12-30)

Jason, 2026-12-30: "now build the parts of CR-012 phase 5 which aren't blocked". That is 5a, 5b, 5c's SmartArt and 5e. Charts wait
on CR-009, and embedded packages (5d) on section 22's D2 and D3 and a number formatter for workbooks. The oracle is docx4j
`4f78b9c15`, its 17.3.10's code.

**The default text output changes** in four ways: an equation is LaTeX between `$`, SmartArt's text comes after the paragraph
holding it, a plain-text or WordprocessingML `altChunk` is read at its place, and a field with no end no longer hides what follows it
(36.9). `math: latex`, `smartart: true` and
`altchunks: true` were always the defaults; the content was missing. `smartart: false` and `altchunks: false` leave theirs out.
`fields: update` is off by default.

### 36.1 Equations as LaTeX (5b, REQ-604)

`src/model/math/`: `OmmlToLatex`, a port of docx4j's, exported. An equation holding something outside its subset throws
`OmmlMathException`, and the text model then writes the equation's text, as REQ-604 has it. The view's revisions are respected
inside an equation, CR-041's nested ones too. There is no LaTeX or MathML reader here.

### 36.2 SmartArt (5c, REQ-511)

`src/model/text/drawings.mts`. A diagram's text is its data part's, in the diagram's order (the `parOf` links by `srcOrd`), a
paragraph for each line at `<paragraph>/smartart:N/i`. A data part that can't be read raises `content.not_read`.

### 36.3 Chunks (5e, REQ-513)

`src/model/text/altChunks.mts`:
- **plain text** is a paragraph for each line, decoded by its byte-order mark, else as UTF-8, else as windows-1252;
- **a .docx or Flat OPC chunk** is read one level down, its blocks at `<chunk>/altchunk:0/...`, its notes numbered on their own;
  its own chunks aren't expanded, and a warning about it names the chunk's part, the one a host can find;
- **HTML, XHTML, MHT and RTF** aren't expanded: there is no reader for them here. Each raises `altchunk.not_expanded` with its part
  and content type, as before.

Parts are read before the walk (`PackageTrees.prepare`), since the walk is synchronous and a part's bytes aren't. The inspector
gives a finding in a chunk or a diagram its address there.

**`outline()` leaves both out.** It lists what an address reaches, and neither a chunk's paragraph nor a diagram's line is one of
the body's, so the editor's outline doesn't change.

### 36.4 Fields computed (5a, REQ-506, REQ-523, REQ-524)

`src/model/fields/`, internal: the field code's parser, formulas, `IF` and `COMPARE`, the three formatting switches, dates, document
properties, list numbers, counts, and one table of evaluators (`computeField`). `fields: update` computes what docx4j's text model
computes: `=`, `IF`, `COMPARE`, `SET`, `REF`, `NOTEREF`, `SEQ`, `SECTION`, `QUOTE`, `ASK`, `FILLIN`, `SYMBOL`, `LISTNUM` and the `AUTONUM`s,
`NUMWORDS`, `NUMCHARS`, `DOCPROPERTY`, `DOCVARIABLE`, `INFO`, the properties' own fields (`TITLE`, `CREATEDATE`, `SAVEDATE`, `TEMPLATE`, ...),
and `FORMTEXT`'s default text. Every other field, a locked one, a `REF` for a paragraph's number or place, and one whose computing
gives an error REQ-506 doesn't show, keeps its stored result. `DATE`, `TIME`, `PRINTDATE`, `PAGE` and `PAGEREF` are never computed. A computed field has `updated: true` on its `TextField`, and its text no `officeOffset`.

- **Nested fields** are computed first and given to the outer one.
- **A `REF` before its bookmark** reads the bookmark's text as the document stores it, from a first reading made when the first
  field is met; one after it, the text as computed.
- **Numbers** are in the symbols the document records (`w:decimalSymbol`, `w:listSeparator`), whatever the host's.
- **Dates** are in the package's zone (`pkg.dateTimeZone`, CR-018), their names from `Intl`, their default form and AM/PM from Windows'
  own table (`windowsDateFormats.generated.mts`, 574 cultures). `Intl` is never let fall back to the host's language.
- **Block by block** (section 17.13): a block's counters and bookmarks are those the blocks before it leave, and the first
  reading is shared by a context's siblings, so a block costs about 1 ms after the first.

Without `update` two things change. A list number's stored result is left out, as Word leaves it out (REQ-506), and a `SYMBOL`'s
character is always given. A nested field's stored result, which Word writes as `w:instrText` after the `separate`, is now that field's
result in the block model, as docx4j has it.

### 36.5 Properties parts that can't be read

`WD 0.72 (4)`, `defect (d)` and `defect (e)` of `broken-part/` are claimed: a field reading such a part takes it as absent, and
`part.not_read` says so once. Of that suite only `WD 0.72 (3)` is left, 18 rows.

### 36.6 How it was checked

- **The suite.** `phase0/` 1,406 rows pass and 413 wait (1,159 and 655 before); `broken-part/` 1,299 and 18 (564 and 753);
  `compact/` 201 and 15 (195 and 21); `dpp/` as it was. REQ-506, REQ-513 and REQ-604 are claimed. The whole-document goldens agree but
  for the chart's lines.
- **Equations.** 250 of them, docx4j's LaTeX for each (`test/latex/`), the ten it refuses refused.
- **The evaluators.** 60,000 random field codes in two sets of number symbols against docx4j's own; every answer the same but for
  36.7's. 3,000 of them are committed (`test/fields/instructions.tsv`).
- **docx4j's field probes**, 133 documents, four readings each: the same but for the dates of 36.7 and one document (36.8).
- **1,685 documents**, four readings each: no field differs but for those dates.
- **Word 365.** docx4j's rounds for these fields, read here against Word's own results: 115 formulas and conditions, 25
  fields of references and properties, 49 list numbers, the counts, six documents lacking properties, and numbers and dates under en-AU,
  de-DE and fa-IR. Each difference is docx4j's too, with its reason in `fields.test.mjs`.
- **Runtimes.** The new tests pass on Node 18, 20, 22 and 24. Node 20's own decoder reads `windows-1252` as ISO-8859-1, so that a
  curly quotation mark in a plain-text chunk came out as a control character; it is decoded with this package's own table now
  (`decodeWindows1252`), and so is an HTML chunk in the inspector, which had the same fault.
- **SmartArt and chunks.** 25 documents built for `text-chunks.test.mjs`, each read alike by docx4j but for CR-037's warning.

### 36.7 Where it departs from docx4j

- **A date's names are in the language of the field's own runs**, as REQ-524 and Word 365 have it. docx4j's text model uses the
  document's for every field.
- **A number format of a value that is no number** (`\* Roman` of a word) leaves the value; docx4j wrote `1`, until its 17.3.10. So does a `\#` picture since CR-042 section 14.7, where both had `!Syntax Error`.
- **`NUMWORDS`** counts words divided by a tab or a line break as two, and counts text moved in; docx4j doesn't.
- **`part.not_read`** is raised for a properties part a field reads, as REQ-801 asks; docx4j raises none there.
- **`USERNAME`, `USERINITIALS`, `USERADDRESS`, `FILENAME` and `FILESIZE`** keep their stored results: a package here knows no user
  and no file name.
- **A formula that comes to infinity** keeps its stored result; docx4j writes `∞`.

### 36.8 Left, and found

- **Left:** charts (CR-009); embedded packages, and with them `embedded: true`, still refused; an HTML reader; `WD 0.72 (3)`.
- **A field with no end** hid what followed it: section 36.9.
- **`fields/cr067-dates/date-forms-r1.docx`**, a docx4j probe, can't be read here at all: a revision's `w:date` with no time
  (`2024-02-03`) fails the main part in the runtime. The objects package's CR-028 (2026-12-30, unreleased when this was written)
  reads it as Word does, as midnight with no zone. `dates.test.mjs` pins the failure until the range is raised. Found with it, and
  fixed here: a `w:date` with a time but no offset gave an invalid `TrackedChange.date`, since the runtime gives an absent zone as
  NaN (`zoneMinutes`, `model/calendarText.mts`).
- **A `DOCPROPERTY` date that ends in `Z`** isn't reformatted by its `\@` picture, here and in docx4j; Word does. Here it is since CR-042 section 14.6.

### 36.9 A field with no end (2026-12-30, as Word shows it 2026-12-31)

Jason: "can you fix the unclosed fields issue and ask docx4j agent to do the same?" And, once Word had been asked: "change the text
model and the inspector here to show an unclosed field's code as ordinary text".

A complex field whose `end` its story doesn't hold used to hide the rest of the story, in docx4j's text model as in this one:

| The field | Default reading | `fields: update` |
|---|---|---|
| Computed (`= 1+1`), with a `separate` | right | the result, then nothing |
| Any, with no `separate`, or a `begin` alone | nothing after the `begin` | the same |
| `SET`, a list number, a table of contents (`toc: false`) | nothing after the `separate` | the same, a list number's own number shown |
| `HYPERLINK` | the text, all of it the link's | the same |

Of the default reading, the second row and the table of contents are in every release since 0.6.0, and the `SET` in 0.9.0; the list
number, and all of `fields: update`, were never released.

**What Word 365 does.** The round `core-ts-field-no-end` (2026-12-30, build 20326.20440): 16 files, each run twice, all opened silently.
Word has no field there. It drops the field characters and keeps all the rest as text, the code included, and saves it so:

| The file | Word shows |
|---|---|
| `= 1+1` with a stored result, no end | `before  = 1+1 9 same` |
| the same with no `separate` | `before  = 1+1  same` |
| an `IF` holding a field, with one end between them (`10-`) | `before  IF 1 =  1  "yes" "no" OLDIF same` |
| an unended field round a whole one (`11-`) | `before  PAGE r 9 same` |

The third row shows one thing more: a `w:instrText` in the result of a field that has its end is text too.

**The rule.** Each `end` closes the last `begin` still open, in one story, over the runs the view reads. What is open where the story
ends has no end and is no field: it isn't computed, counts nothing, sets no bookmark, links and hides nothing, and has no `TextField`.
Its code and what follows are the document's text. So is any `w:instrText` in no field's code, one with no field character near it
included, which closes CR-021's D5. Hidden code is hidden text. `field_codes` changes none of it. Later fields are computed as ever.

**One case is left as it was:** code that is in a field's code in the document as stored, and outside every field only in the view,
because the field was deleted in part with changes tracked. A real document deletes a `REF` so, and would show ` \* MERGEFORMAT `.
Word hasn't been asked about that. An `end` tracked as deleted is the same case: what follows is text, and the code isn't shown.

**How.** `Extractor.hasNoEnd`: the first `begin` met in a story has the whole story's field characters paired, in the view, once for a
context (`noEndsIn`); such a `begin` opens nothing. `isTextCode`, asked only of an instruction met outside every field's code, pairs
them again as stored (`codeInNoField`). Content read on its own is looked up in the story it is in, through its parents, so that the
first paragraph of an ordinary table of contents is still in it. `ListNumbers`, which counted every later `LISTNUM` as inside such a
field, and the `textbox:` addresses (`textBoxesOf`) go by `noEnds` in `fields/mainStory.mts`. The addresses count a field begun inside
a simple field now, without which a box after one had an address nothing found.

**The warning, `field.no_end`** (Jason, 2026-12-31: "field.no_end is a good idea"). At the paragraph the field begins in, once a paragraph, for a field with no end in the view read; nothing
for an `end` or a `separate` alone, or for a `w:instrText` near no field. The text and the warning are the same at every value of `repair`: Word opens these files with no prompt, so there is
no repair to take or refuse, and the repair policy's first tier asks for Word's reading with a warning. docx4j gives none; the name is offered to it and to docx4j-python.

**Word doesn't add the missing end when it saves.** It saves the text it shows: the unended field's `begin` and `separate` go, and its code becomes ordinary text (files 01 to 11, 14 and 15). A
stray `end` or `separate` goes too (12, 13), and a field that is whole stays one (16). Where one field is inside another with one `end` between them, that `end` is the inner field's, which stays
a field (10, 11). A save here writes the markup as it was read.

**The inspector.** The code is text a person sees, so there's no `field.code` for it, nor `field.external`: Word has no field there to
follow. It's inspected as the text beside it is, so hidden, white or tiny code has that finding (`shownCode`). A field with no end in the
file but with one in some view of its tracked changes, or in the text box or note it's in, is still reported as a field. This replaces the
rule of 2026-12-30, never released, by which every such field was reported.

**docx4j** has both rules (`9b5305623`, its CR-046 section 13, `FieldWithNoEndTest`), and is where the case left as it was and the
inspector's come from.

**Checked.**
- The 16 files (`test/fields/no-end/`) read as Word's text save of each, and as Word's own save of each read here.
- Fifteen shapes in six readings, whole and by block, in `fields.test.mjs`.
- 3,016 documents of fields put together at random, tracked, hidden and nested, in text boxes and simple fields: six readings and every
  finding of each are docx4j's, with no difference. 2,700 of them differ from each other in their text.
- The 1,685 documents of 36.6 in four readings: one reading changed, docx4j's probe of a bare `w:instrText` in a header
  (`br2-3`, in the original view), which is Word's now. Their 16,390 lines of findings are the same.

**Left.**
- `Paragraph.text` and `Body.text` leave the code out, as they do any field's. Word's Office JS hasn't been asked, though Word's save has
  it as text. Edits go by those characters, so it's a change of its own.
- A box in the code of a field that is whole, but whose code runs into the next paragraph, is still numbered by `textBoxesOf` as it was.
- A table of contents with no `separate`, begun in one paragraph and ended in another, under `toc: false` with `field_codes`: read a
  block at a time, its first paragraph keeps the code the whole reading takes out. As before.

### 36.10 A field that ends in another's content that isn't read (2026-12-31)

docx4j-python found it by comparing random documents with this package's reading. A `w:fldSimple`'s content isn't read where it is a table of contents left out, a list number under
`fields: cached`, or a stored result where another is shown, nor where a computed field round it hides it. A complex field may end in such content. Its `end` was never met, so it stayed
open and hid the rest of the story:

- in the default reading, where that field is a table of contents;
- under `fields: update`, where it is computed (a formula, `SET`, `SEQ`).

The first is in every release with the text model; the second was never released. Word hasn't been seen to write such a file: none of 1,685 local documents has one, nor of docx4j's 3,132.
Word 365 refuses to open one (the round wd116, 2026-12-31: a field with one end in a `w:fldSimple` and the other outside it).

**Now** such content is passed over for its field characters (`Extractor.passBy`; docx4j-python's `_pass_by`, `7477c03`). It still shows nothing. A field that ends there is read as it would be
with its `end` outside: computed, recorded, and what follows its `end` read, that in the same content too where nothing else hides it. One that begins or separates there is taken up the same way, so text
after the content that is its code is hidden under `fields: update`, as it was in the default reading.

Which simple fields another field crosses is found by the walk that pairs the field characters (`pairsIn`, section 36.9), once for a view in a context. Content that no field crosses is skipped as before.
That walk goes into every simple field now. Under `toc: false` it left out a table of contents, so a field ending in one was taken to have no end.

**Checked.** docx4j's 40 shapes, and 20 more, in seven readings, in `fields.test.mjs`. Of the 3,016 random documents of section 36.9, 19 read differently, all under `fields: update`; in none does computing
fields show text the default reading hides, but for a list number's stored result, as REQ-506 has it. docx4j has the same rule since its `dda8617fd` (for
17.3.10): on the 3,016 documents the six readings and every finding are its own, with no difference.

### 36.11 What is tracked inside an inserted field, in the views (2026-12-31)

docx4j-python found it (its CR-011 section 21), and docx4j has the same fix (`13d714914`, its CR-046 section 14). Jason: "yes to both".

**The fault.** Word's form of a field inserted under tracking is a `w:ins` round its instruction, its result plain, and a `w:ins` round its end. The listing makes one change of it, and what is tracked inside is found by
Accept All and Reject All when they list again. A view's plan is made from one listing, so it had none of that. Against REQ-406:

- the accepted view showed text deleted or moved away inside the field's own `w:ins` pieces, or in an equation in its result;
- the original view showed an equation's inserted text;
- a kept `mc:AlternateContent` among the field's runs showed both its deleted and its inserted text in both views.

Accept All and Reject All were right. So was a text box in the field's result, which this package lists on its own. Every release with the text model has the fault.

**The fix.** `Listing.after`, which only `ResolvedView` passes: at an inserted field, what is left once the field is accepted or rejected is listed too (`leftOfField`), over the list as the resolution leaves it. The public
listing, its counts and resolve-all are as they were: the field is one change to a caller.

**Checked.** docx4j's `InsertedFieldViewTest` is mirrored in `inserted-field-view.test.mjs`, with two shapes more. docx4j's 4,000 random tracked documents: 3,683 of the 8,000 views differed from their resolved copies, and 151 do now (below).
The accepted and original views are docx4j's in every reading of all 4,000. None of the 1,685 local documents reads differently.

**Two differences left, neither from this:**

- **The 151:** the last paragraph of a text box, a control, a cell or the body, its mark inserted. This package's Reject All puts its text in the paragraph before and takes the paragraph away, since a paragraph this package
  appends under tracking carries its own mark (CR-002 section 13). docx4j's Reject All only drops the mark, and the original view here does as docx4j's. So the view has one paragraph more than the resolved copy. Not changed: which
  of the two should give way is a decision of its own.
- **`markup`:** an equation in a text box in an inserted field is marked with what is tracked in it. docx4j's original plan drops the field and lists nothing in its text box, so its markup view has no mark there, or
  shows an inserted run as deleted.

## 37. A field deleted in part, and an inserted last paragraph, in the views (2026-12-31)

CR-002 section 79 has the rules and Word's rounds. In the text model, for REQ-406 and REQ-409:

- **accepted:** a field with its begin or its end deleted isn't there, nor what is in it; what is either side of it is one paragraph;
- **markup:** its result is deleted text, `{--Table 1--}`, whichever of its marks the deletion holds (docx4j's `Extractor.withField`);
- **original:** an inserted last paragraph goes or stays as Word's Reject All has it.

So `field.no_end` isn't raised in the accepted view for a field whose end is deleted, which section 36.9 had: there is no field left to have no end. docx4j's `FieldWithNoEndTest` changed the same way.

A range marker alone (a bookmark's, a comment's) doesn't keep a paragraph from counting as empty when a mark goes, in a view as in the resolution.

## 38. A field's `\* Caps` and `\* FirstCap` as Word 365 has them (2027-01-01)

Section 36.4 took docx4j's rule: each word, or the text's first letter, a capital and the rest small. Word's answers are other ones, in the round `core-ts-numfmt-2` (231 fields, made for it; each run twice, the same) and in CR-042's
(section 9.4 there). Jason: "yes", to following the round.

- **A word** is letters and digits, with an apostrophe inside it. A hyphen, a slash, a bracket or a space of any kind ends one: `Mary-Jane`, `And/Or`.
- **`\* Caps`** gives each word a capital and small letters. But where the text has a small letter anywhere, a word with none is left as it is **if any character comes after it**: `one TWO three` is `One TWO Three`, `one TWO` is `One Two`,
  `in the USA.` keeps `USA`, `mary SMITH-JONES` is `Mary SMITH-Jones`. Where it has none, every word changes: `ONE TWO` is `One Two`. Spaces at the end stay.
- **`\* FirstCap`** makes the first letter of the first word a capital and changes nothing else: `(one) (TWO) three` is `(One) (TWO) three`. A first word that starts with a digit is left: `2nd 2ND place`.

`fields: update` was never in a release, so no output that has been out changes. docx4j has `FirstCap` so since its `f79d25de6`.

Capitals by the run's language (`İstanbul`), two such switches in one field, and `CardText`, `OrdText` and `DollarText` came the same day, with CR-042 phase 4 (its section 12). docx4j's round `caps-w1`, that day, has Word's answers for a typographic apostrophe,
which is as a plain one, and text all in capitals that ends in punctuation, which changes: `One Two.`. It added three rules on apostrophes (CR-042 section 12).

**Checked.** `fields.test.mjs`: 220 of the 231 as Word's (all of them since CR-042 phase 4). Of docx4j's answers to 3,000 field codes, 40 (35 with a decimal comma) differ now, by the case of letters or a space at the end.

## 39. A field that shows an error: `field.error_result` and `field.differs_from_word` (2027-01-02)

WD 0.117's REQ-529, which Jason approved as drafted on 2 January 2027, having asked for both here the same day. docx4j's are in its `e50b3c88e`. The text doesn't change because of either.

**`field.error_result`** is raised where a field's result in the text, stored or computed, is one of Word's error messages and no value: `Error! Bookmark not defined.`, or its like in 17 other
languages, in any case, since `\* Upper` changes the message too; or for a formula, `!` and a letter, `!Syntax Error` (`src/model/text/fieldErrors.mts`). It is at the block the field is listed in, once a
block, at every value of `fields` and in every view. In the `markup` view a result is read as it was before its tracked changes and as it is after them, and either one counts
(`FieldState.before` and `after`). It has no `detail`, since some messages quote the document.

Not raised: for what a person typed (`FORMTEXT`, `FILLIN`); for a result that isn't in the text, a `SET`'s, a list number left out, hidden text, a table of contents under `toc: false`, an operand in
another field's code; or for text in no field.

**`field.differs_from_word`** is raised under `fields: update` where a value is computed here and Word is known to show an error message in its place. Its `detail` is that message, with any `\* Upper` after
the switch that failed applied. There are two such cases: a number from 0.5 up to 1 in a format of whole numbers, 1 here (CR-042 section 13.6); and a custom property stored as a `vt:date`, which Word doesn't read (CR-042 section 14.7). `FieldContext.wordShows` carries it. Nowhere does this package write a
value where Word is known to show nothing. An amount that only differs from Word's, `\* DollarText` of 14.999, isn't said, by the rule; and where Word's own error is written here for an amount
Word writes, -0.5, it is `field.error_result`.

**A difference from docx4j**, not in the rule: docx4j takes `Erreur!` with no space too. It also raised both for a computed field in hidden text, which the text leaves out, until its `5bb246c52`.

**Checked.** `fields.test.mjs`: docx4j's `FieldWarningsTest` where this package computes the same, each case in both forms of a field, and the cases above. Two of the 338 documents of the text goldens hold such results, nine of
them, each a real message of Word's; the goldens are older than docx4j's warning, so `text-parity.test.mjs` names them.
