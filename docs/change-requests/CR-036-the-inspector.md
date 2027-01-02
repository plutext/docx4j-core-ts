# CR-036: the inspector, WD section 9 (REQ-901 to REQ-907, REQ-1204), a port of docx4j's CR-050

**Status:** Proposed 2026-11-30. The editor (docx4j-ts-editor) asked for it, relaying Jason's decision of
2026-11-30 that its Text tab show the full inspection. D4 to D9 decided by Jason on 2026-11-30, as recommended ("D4 to
D9 as recommended"), and D1 to D3 the same day, as recommended ("D1 to D3 as recommended"); section 6.1. Every
decision is taken. Phase 0, the suite at the 17.3.7 release, done 2026-11-30 (Jason: "start CR-036 phase 0"; section
5.1). Phase 1, the frame, the inventory and the payloads, done 2026-12-01 (Jason: "start CR-036 phase 1"; section 5.2).
D10, a resolving load, decided 2026-12-01 as recommended (section 6.1). Phase 2, the stories and the addresses, done
2026-12-01 (Jason: "start phase 2"; section 5.3): the table's 204 rows of every kind but phase 3's docx4j's field for field,
addresses included, but the 7 D7 names, which wait on CR-012's phases 5c and 5d. Its properties moved onto the
`PropertyResolver` with the cell context 2026-12-01, following docx4j `99112e16c` (Jason: "go ahead, follow 99112e16c";
section 5.4), the suite copied at docx4j `9296d18b0`. Phase 3 designed 2026-12-01 (Jason: "design inspector phase 3";
section 2.6), reviewed the same day, and its three new decisions, D11 to D13, decided as recommended (Jason: "D11 to
D13 as recommended"; section 6.1). Phase 3, the embedded faces and the metafiles' text, done 2026-12-01 (Jason: "build
phase 3"; section 5.5): the table's 227 rows of any environment and an HTML reader absent docx4j's field for field, the
adapter claiming REQ-901, REQ-902, REQ-904 to REQ-907 and REQ-1204. docx4j CR-050 phase 7's four changes to D18's
font tests (`d0566e30b`, `13d12be39`) and its narrowed SYMBOL text (`4a59d6fe9`) followed 2026-12-01 (Jason: "docx4j's
d0566e30b, 13d12be39 and 4a59d6fe9 here as CR-036 section 5.6"; section 5.6), the suite copied at `4a59d6fe9`. Whether a
finding is in an output judged by the formatting that output's view reads, docx4j `15ce88760` (WD 0.114), done 2026-12-29
(Jason: "yes"; section 5.7). Phases 0 to 3 released in 0.10.0 (2027-01-02).
Phase 4 not built.
Phases 0 to 4 (section 5).

**Counterparts:**
- docx4j's CR-050 (`docs/developer/change-requests/CR-050-inspect-hidden-content.md`), the reference. It is done:
  phases 0 to 4 on 2026-10-21 (`2853b7280`), and phase 5, the Markdown report, on 2026-10-30. The port is against the
  17.3.7 release (tag `docx4j-17.3.7`, `6bd641973`, 2026-11-28). No inspector class or inspection table has changed
  on `VERSION_17_3_8` since that tag (read 2026-11-30).
- The portfolio's specification, *WordprocessingML Text Extraction*, WD 0.105 (`docs/text_extraction_specification_wd.md`),
  cited as **WD**: section 9, REQ-901 to REQ-907; the inspector class of section 12.1; REQ-1204.
- The suite's contract, `INSPECTION.md`, and its oracle, `support/inspect_oracle.py`, both in `test/text-extraction/suite/`.
  The oracle is a second reading of the rules, in Python, using lxml and fontTools.
- This package's CR-012, the text model. Its sections 5 and 9 put the inspector out of scope. The suite's inspector rows
  pend there as "the inspector (CR-050)": 215 at the 17.3.5 copy (186 for REQ-901 to 907, 5 for REQ-1204, 24 for
  REQ-903).
- The editor's ED-005 section 12.138 (uncommitted there), the Text tab, and ED-008 section 3.1, its `textPackageOver`.
- No other port has an inspector. docx4j-python's CR-011 keeps it out of scope (its section 3.7). This would be the
  first port.

## 0. Summary

**The objective** is WD section 9's. The inspection reports, without judging intent, where the text an agent holds
diverges from what a person sees, and from what Office would open. It puts each finding in one of four groups for a
given output:
- **unseen:** in the text but not seen (white or tiny text, zero-width and bidi characters, a box off the page, a
  collapsed heading's body, a glyph an embedded face draws as another or as nothing);
- **omitted:** in the file but not in the text (hidden and deleted text, an unselected branch, an unused header, field
  codes);
- **active:** what Office would fetch or run (macros, external fields and relationships, ActiveX, a chunk's scripts,
  `w:updateFields`);
- **info:** the file's other surfaces.

It is no attack detector. Each finding is a channel, reported whatever its text says.

**Why now.** The editor's Developer perspective has a Text tab: `Texts.of`'s text under WD section 10's options, with
the result's warnings and metadata under it. Jason wants that report to be the full inspection, since extraction
quality is a selling point. The editor builds no engine work itself. It would call:
- an operation over the package it hands the text model, its unsaved edits included;
- findings in REQ-901's form, `{kind, location, address, visible, reveal, excerpt}`, with the status, the skipped and
  undecided entries, and the limitations;
- all of it read-only, never fetching or computing, and safe in a browser.

It doesn't need REQ-903's counts in `Texts.of`. A companion `inspect` tool could follow on the same call.

**Proposed:**
- `Inspect.of(pkg)` in `src/model/text/`, exported from `./model` and `.`;
- `Inspection` and `InspectFinding` as docx4j's, every kind of REQ-902, and REQ-904 to REQ-907 (section 2);
- the suite's REQ-1204 checks through the adapter's `inspect` hook, which the runner already has (section 3);
- REQ-903's counts under `inspect: true`, docx4j's option name, off by default (phase 4).

Nothing in extraction changes (REQ-904).

## 1. What exists today

**The text model and the engine already hold most of what the rules read.** Each row below says what the inspector would
take, and what it lacks.

| Need | Where this package has it | What it lacks for the inspector |
|---|---|---|
| effective run and paragraph properties | the `PropertyResolver` (parity with docx4j), table conditions (CR-007), theme colours as Word draws them (CR-008 phase 2, `WordColors`) | a contrast test (WCAG); the size slot (`w:szCs` for a complex-script character) |
| every branch | `selectedBranchOf` by Word's 114 namespaces (CR-029), the `'every'` walks (CR-013) | a walk before any selection, in each story |
| stories and references | the text model's notes, comments and their anchors (REQ-504), headers and footers by section, the glossary, text boxes | the stories the text model doesn't read: an unused header, an unreferenced note |
| revisions | every story's tracked changes, authors and dates (CR-011) | the location of each occurrence |
| fields | the text model's field reading under `fields: cached` (CR-012 section 23) | the keyword rule for `field.external`, `fields.auto_update` and `fields.print_update` |
| links | `LinkTargets` (CR-012 sections 21 and 21.2: a target's two readings, `javascript:` refused) | the link rule's web and active kinds |
| bindings | `StoreItemResolver` (CR-020), bound values, placeholders (CR-002 section 63) | the stored surface compared with the bound value |
| pictures | `docPr`, extents and VML styles typed; an SVG's part found through `svgBlipOf` (CR-002 section 52) | an SVG's `<text>`; page geometry for `shape.off_page` |
| integers | the objects package's `WORD_INTEGER_STORAGE`, read through `model/wordIntegers.mts` (CR-017) | a finding at the element's path, per occurrence |
| parts | every part, its content type and relationships; xlsx and pptx packages load | the kinds of the inventory |
| element paths | CR-006's binder (`binder.mts`: which object each element of a marshalled snapshot came from) | paths under WD Table 9.1's prefixes |

**What it can't see today:**
- **Embedded faces.** There is no font-file reader. `FontFallback.mts` notes that a font's `cmap` is a later CR.
- **Metafiles.** There is no WMF or EMF reader.
- **HTML chunks.** There is no HTML reader, so the adapter advertises `html reader absent`, and a chunk would be
  `not_decoded`.
- **Embedded packages, charts and SmartArt, in the text model.** These are CR-012's phases 5c and 5d, unbuilt.
  `embedded: true` is refused, and a chart or SmartArt contributes nothing. So the text model can't give the address
  of a finding there (D7).

**docx4j's inspector** is 14 classes in `org.docx4j.model.text`, 7,895 lines, against the 7,348 of this package's
whole `src/model/text/`. Three files hold most of it:
- `InspectWalk`, the stories and the inventory, 2,580 lines;
- `InspectFace`, an embedded face, 524;
- `InspectXml`, paths and DOM, 514.

The oracle is 2,672 lines.

**The suite at the 17.3.5 copy:**
- `expected-inspection.tsv`: 242 rows over five fixtures, 57 kinds;
- `expected-inspection-status.tsv`: 8 rows.

The 17.3.7 release changes 7 rows and adds a sixth fixture, `extraction-probe-opaque.docx` (cases 83 to 85): two
`object.embedded` findings at OLE binaries, and an `alt_text.name`. Case 63's Fallback becomes the unselected branch,
and its alt text with it (docx4j `824565363`: `wpi` is understood).

## 2. Design

### 2.1 The operation and its input (D2)

```ts
const inspection = await Inspect.of(pkg);                        // read-only; never fetches, imports or computes
inspection.findings;                                             // InspectFinding[], in docx4j's order (section 2.4 of CR-050)
inspection.counts(options, 'plain' | 'markdown' | 'blocks', capabilities?); // { unseen, omitted, active, info, lowerBound }
inspection.status;                                               // 'COMPLETE' | 'PARTIAL'
inspection.skipped; inspection.skippedBeyond; inspection.undecided;   // REQ-907's entries, `reason@chain|part|path`
inspection.limitations;                                          // REQ-904's statements, each starting with its identifier
```

**The finding.** An `InspectFinding` carries:
- `kind`;
- `location`, which is `{ chain, part, path, start?, endPath?, end? }`;
- `address`, `visible` and `reveal`;
- `excerpt`, `excerptLength`, `excerptCut` and `summary`;
- `subject` and `parsed`;
- `isIn(options, format, capabilities)` and `group(...)`.

**Departures from docx4j's names**, recorded as CLAUDE.md asks:
- Getters become properties.
- Java's enums become string unions: `Status`, `Format` (`'plain'`, `'markdown'`, `'blocks'`) and `Capability`
  (`'html reader'`).
- `Inspect.of` is async, since a part's contents are.
- There is no `capabilitiesOnClassPath()`: this package has no HTML reader, so the capabilities are empty.

**The input.** `Inspect.of` takes an `InspectPackage`: `TextPackage` (section 2 of CR-012) widened by what the inventory
reads, which is every part with its name, content type and bytes, and each part's relationships. A
`WordprocessingMLPackage` satisfies it.

The editor's `textPackageOver` returns a proxy over the session's `WordprocessingMLPackage`. That proxy hands every
member but the main part's contents to the package, so it satisfies the type too, once the editor declares the wider
type. Two rules make the editor's view work:
- **The main part comes from `getMainDocumentPart()`**, whichever route the walk reaches it by. The proxy answers the
  main part's contents only on the part that accessor returns. The package's parts and relationships reach the real
  part, whose tree is the file as opened until the editor hands the session's tree over (the editor's note of
  2026-11-30, from `textmodel.mts`). So the inventory, walking parts by name or by relationship, reads the part whose
  name is the main part's through `getMainDocumentPart()`, as `Texts.of` reads it, and never through the part it met.
  A host's view then needs to answer the main part's contents on that one route only.
- **Each XML part is read through `readContents()`, never `getContents()`.** So a part unmarshalled with unsaved edits
  is read as it stands, and an untouched part is read privately and stays untouched. A save after an inspection writes
  what it would have written before (CLAUDE.md's first mechanic).

### 2.2 What it reads (D3)

docx4j's inspector marshals each JAXB part once to a DOM, links each element to its object (`InspectXml`), and walks
the DOM. The text model's resolution and addresses are found through the links. This package would do the same:
- **The walk.** Each XML part's tree (as `readContents()` gives it) is marshalled once to a snapshot through CR-006's
  binder (`bindSnapshot`), and the walk reads the snapshot.
- **Properties.** The `PropertyResolver` and the colour resolver read the objects the binder links.
- **The marshal.** It runs with normalising off (CR-015), so a colour is read as stored and as Word reads it
  (`WordColors.normalise`), not rewritten. It passes no report callbacks. An inspector's own marshal must not report
  the values its findings report (WD's Integers NOTE, docx4j CR-066 D14).
- **Paths** are written by the inspector under WD Table 9.1's prefixes, not the objects package's prefix table, with
  positions counted among same-named siblings.

A read's own passes run first, as in docx4j, where JAXB reads the tree its load passes give:
- CR-021's breaks;
- CR-026's read-through;
- CR-028's root.

So a path is the repaired tree's. What a read drops (`part.skipped`, CR-025) isn't in the snapshot and isn't inspected.
docx4j is the same: JAXB drops it too.

**Payloads** are decoded by the inspector, never converted, and charged to REQ-907's budgets as they are decoded:
- an embedded docx, xlsx or pptx, or a docx or Flat OPC chunk, loaded one level deep through `OpcPackage.load` (fflate,
  already a dependency); one that won't load is `unreadable`;
- an HTML, XHTML or MHT chunk scanned for scripts, event handlers and external references (D6);
- an SVG part parsed as XML;
- a metafile's text records (D5);
- an embedded face (D4).

**Never fetching** is by construction: nothing in `src/model/text/` calls a network API. A test makes `globalThis.fetch`
throw while it runs (section 3). **Browser-safe** is the existing rule that nothing outside `./node` imports a `node:`
builtin.

### 2.3 The kinds

Every kind of REQ-902 is built by docx4j's rule, the table's rows being the test. By what each needs:
- **From the tree and the inventory alone** (phase 1):
  - `part.macro`, `part.activex`, `part.unknown`, `ink`, `people`, `properties`, `custom_xml`, `doc_vars`, `rsids`;
  - `settings.update_fields`, `relationship.external`, and the relationship form of `hyperlink.web`;
  - `altchunk`, `altchunk.script`, `altchunk.external_ref`;
  - `object.embedded` and the six `embedded.*` kinds.
- **From the stories before selection, with the resolver** (phase 2):
  - the text kinds: `text.hidden`, `text.web_hidden`, `paragraph.hidden`, `text.near_background`, `text.tiny`, the
    four `chars.*` kinds, `text.formatting_join`;
  - revisions and branches: `revision.deleted`, `revision.moved_from`, `revision.author`, `mce.branch`;
  - stories and controls: `story.unused`, `sdt.stored_surface`, `sdt.placeholder`, `comment`, `header_footer`, `note`,
    `glossary`, `watermark`;
  - fields and links: `field.code`, `field.external`, `fields.auto_update`, `fields.print_update`, the field form of
    `hyperlink.web`;
  - pictures and objects: the three `alt_text.*` kinds, `chart.cached`, `smartart.data`, `image.svg_text`, the three
    `shape.*` kinds;
  - and `paragraph.collapsed` and `value.out_of_range`.
- **New readers** (phase 3): `font.embedded`, `font.glyph_blank`, `font.glyph_mismatch` (D4), and `image.metafile_text`
  (D5).

**`hyperlink.script`** is implemented by no inspector yet. WD 0.32's NOTE says the three implement it together, and
until then a `javascript:` target reported as `relationship.external` or `field.external` conforms. So it is reported so
here. `LinkTargets` already reads a target's second reading, ready for when they do.

**Integers.** `value.out_of_range` takes its widths from the objects package's table, one source as for CR-017's
warnings and the setters. The WD says that table was diffed against docx4j's `word-integer-storage.tsv` row for row,
with no measured row differing. Phase 2 checks it again against the 17.3.7 TSV, and against the table's 17 rows.

**Off the page.** `shape.off_page` reads the section's `w:pgSz` and `w:pgMar`. An absent margin is read as Word reads
it, 1440 twips (docx4j's round cr089-p5, this package's CR-035 D4). The fixtures give every margin, so no row depends on
it.

### 2.4 Addresses (D7)

A finding's `address` is the text model's address of the block that holds the content, in the output its `reveal`
names. docx4j reads the package through its text model once for each set of options the findings' reveals name
(`InspectAddresses`), and records the block each paragraph, table, shape, chart, cell and slide went into. A finding's
address is then its element's, its nearest recorded ancestor's, or its first recorded descendant's.

Here the same needs a record in the `Extractor`: an internal hook, off unless the inspector asks, mapping the elements
of a reading to the blocks they went into. No output changes. A test holds every fixture's plain text, Markdown and
block model identical with the record on and off.

Where the text model doesn't yet read the container, the finding's address is absent, and the row's address check
pends naming the statement, its kind, location and other fields still compared (D7). The expected address decides the
dependency, by the REQ-519 segment kinds it holds:
- `chart:` or `smartart:` depends on REQ-511;
- `object:` on REQ-512;
- `altchunk:` on REQ-513.

The finding's reveal doesn't decide it. This is the rule of WD 0.106's REQ-1204 sentence, drafted by the portfolio on
2026-11-30 and uncommitted. That is CR-012's phases 5c (charts and SmartArt) and 5d (embedded). At the 17.3.5
copy that is 7 rows: case 34's `chart.cached`, and six findings in embedded packages (cases 53, 57, 63 and 66).

### 2.5 Bounds, status and limitations

REQ-907's limits are docx4j's constants:
- 10,000 findings;
- 16 MB a payload and 64 MB in all;
- 5,000,000 elements;
- one level deep;
- 1,000 skipped entries listed, then a count.

Each is enforced while decoding. An embedded face's tables are charged by docx4j's measure: 10 bytes a code point,
5 a glyph, and a name's length plus 48. The active kinds are found before the stories, so a limit reached in the stories
never drops them.

The status, the skipped and undecided reasons, and the limitations' text are docx4j 17.3.7's, `unexpected_root`
(REQ-320) among them. The limitations are REQ-904's ten identifiers. Their wording may be this package's, but the
identifiers are the WD's.

### 2.6 Phase 3: embedded faces and metafiles (designed 2026-12-01)

Jason, 2026-12-01: "design inspector phase 3". The reference is:
- docx4j's `InspectFace` and `InspectImages`, unchanged from their phase 3 (`2853b7280`, in 17.3.4) to `VERSION_17_3_8`'s
  head;
- the font and metafile halves of `InspectWalk` at `9296d18b0`: `loadFaces`, `face`, `fontTests`, `mismatch`,
  `features`, and `imageText`'s metafile branch.

D4 and D5 decided the readers. Three questions they left open are D11 to D13 (section 6), decided as recommended the
same day (section 6.1).

**Reviewed** the same day, at Jason's word ("have fable review the design"), by an independent reading (Claude Fable)
against docx4j at `9296d18b0`, the oracle, xmlgraphics-commons 2.11 and D11's dumps. Its corrections are folded in and
were checked against the sources before they were: an `EMR_EXTTEXTOUTW` under a SYMBOL font is kept (section 2.6.3);
Java's `int` arithmetic ported literally, and the `cmap`'s winning subtable's last pair (section 2.6.1); the count in
`font.embedded` (section 2.6.2); D11's malformed-input shapes; D12's runtime Unicode versions; D13's WMF records; and
smaller points in `named()`, `GSUB`, the directory and the tests. None changes a recommendation. It confirmed the rest,
among it `held()` and its charging, the de-obfuscation, the order of the findings and the table's 245, 18 and 227.

**What the table needs.** 23 rows, all in `extraction-probe-inspect.docx`:
- case 65's ten faces: 10 `font.embedded` rows, 7 `font.glyph_mismatch` and 3 `font.glyph_blank` (`FNT65_WORD`,
  `_TWIN`, `_BLANK`, `_ZERO`, `_NAMED`, `_SHARED`, `_CCMP`, `_LIGA`);
- cases 72 to 74's `image.metafile_text`: a WMF in Shift_JIS with ① and a reused object slot; an EMF in UTF-16, ANSI
  and a stock font; and Tika's EMF, seven UTF-16 lines.

With them, 227 of the table's 245 rows are compared. The other 18 are `html reader present`'s.

#### 2.6.1 The face (D4)

`InspectFace.mts` is docx4j's class, line for line:
- **The directory.** Only the nine tables read are kept: `head`, `maxp`, `loca`, `glyf`, `hhea`, `hmtx`, `cmap`, `post`
  and `GSUB`. `OTTO`, `ttcf` or no `glyf` throws `NotTrueType`, skipped `not_decoded`. Any other version than
  TrueType's (`0x00010000`, `true`), a missing `head`, `maxp`, `loca`, `hhea`, `hmtx` or `cmap`, a table past the bytes,
  or a read past them, is an `IOException` in docx4j, skipped `unreadable`.
- **Outlines and advances.** Outlines come from `loca` and `glyf`. A glyph with no bytes, or a simple glyph with no
  contours, has none; a composite has one. Advances come from `hmtx`.
- **The `cmap`.** It reads:
  - platform 0, and 3 with encoding 0, 1 or 10;
  - at most 64 records, and a subtable two records share only once;
  - formats 0, 4, 6 and 12;
  - one budget of 262,144 code points for the whole face.

  A code takes its glyph from the first subtable that maps it, and from that subtable's **last** pair for the code,
  where its segments overlap (`map()`: a later pair of the winning subtable overwrites). Its place in the map's order is
  its first pair's. The map is held as docx4j's three arrays.
- **`post` format 2's names.** An index below 258 is a Macintosh standard name. A glyph with no name is `glyph%05d`, and
  a repeated name is made unique with `#n`, as fontTools does.
- **`GSUB`.** It reads the `DFLT` and `latn` scripts' default language systems, lookup types 1 and 2 and their
  extension (7), and at most 4,096 subtables for a glyph. A malformed table stops the reading, and the substitutions
  read before the fault stand: docx4j caches the glyph's list before filling it, and its `catch` returns it as filled.
- **`held()`.** It is 5 bytes a glyph, 10 a code point, and for the names 8 a glyph plus each name's length and 48. A
  face that would hold more than its allowance throws `OverBudget`.

Two porting rules:
- **Java's `int` arithmetic is ported literally.** docx4j's `u32` is signed everywhere (`getInt32`), its `u16` and
  `s16` are as named, and its casts and sums wrap (`| 0`). The answers depend on it:
  - a format 12 group count read negative runs no group;
  - an end read negative is skipped, as before its start;
  - an offset cast to `int` (`(int) (glyf + start)`) wraps, and Java reads there;
  - a start glyph of `0xFFFFFFFE` is past the glyphs, as `InspectCountsTest` asserts (docx4j-43's review).

  An unsigned read would instead iterate to U+10FFFF, spending the budget, or throw where Java reads on.
- **Reads go through a `DataView`.** Its `RangeError` is docx4j's `ArrayIndexOutOfBoundsException`, "a truncated font".

**A glyph's name** (test 3) is read by docx4j's `named()`:
- the part before a full stop; a name holding `_` (a ligature's) gives nothing, before any lookup;
- then xmlgraphics-commons' `Glyphs.getUnicodeSequenceForGlyphName`:
  - the AGL and the ITC Zapf Dingbats list, which xmlgraphics loads into one map; the aliases it adds
    (`addAlternatives`) are another map, not read here;
  - `uni` followed by groups of four hex digits, in either case (Java's `parseInt`), a trailing partial group ignored
    (`uni00411` is A), each group a UTF-16 unit, so a surrogate passes through (a lone one is `Cs`, never evidence);
  - `u` followed by exactly four hex digits, in either case;
- then docx4j's own rule, `u` followed by five or six hex digits, in capitals only (`u[0-9A-F]{4,6}`);
- and only a name giving exactly one code point counts.

The oracle's `agl.toUnicode` has no Zapf Dingbats names. docx4j is the reference (D1).

**The lists are generated**, by `scripts/generate-glyph-names.mjs` into `src/model/text/glyphNames.generated.mts`, with
`--check`. D4 asked for the licence to be checked first. Checked 2026-12-01:
- xmlgraphics' copies carry Adobe's 2007 notice. It forbids altering the file, but permits derived works "provided
  that the derived work is not represented as being a copy or version of this document".
- Adobe's own repository, `adobe-type-tools/agl-aglfn`, publishes the list under BSD-3-Clause ("Copyright 2002-2019
  Adobe").
- Its 4,281 entries are xmlgraphics-commons 2.11's, line for line, compared through fontTools' copy of `agl-aglfn` at
  `4036a9c`.

So the generator reads `agl-aglfn`'s `glyphlist.txt` and `zapfdingbats.txt` at a named commit, keeps the BSD notice in
its output's header, and `--check` holds the entries to xmlgraphics-commons 2.12's (docx4j's version), from the Maven
repository. Its `glyphlist.txt` is byte for byte 2.11's (the same SHA-256). `zapfdingbats.txt`'s notice there is read when it is fetched. If it isn't BSD-3-Clause, its 201 entries come
from xmlgraphics' copy under the derived-works grant, and the header says so.

**De-obfuscation.** An absent or empty `w:fontKey` leaves the bytes as they are. Otherwise the key, its braces and
hyphens taken out, must be 32 hex digits, and the face 32 bytes or more, or the face is `unreadable`. The face's first 32 bytes are XORed with the key's bytes reversed (docx4j's
`k[15 - i % 16]`), in a copy, so the part keeps its own bytes.

#### 2.6.2 The tests on a face

`fontTests` and `mismatch` are ported as docx4j has them:
- **The face** is chosen by the character's font (`fontOf`, phase 2's, from the resolver's properties) and the run's
  resolved bold and italic: `embedRegular`, `embedBold`, `embedItalic` or `embedBoldItalic`.
- **Not tested:** a character the face doesn't map, or maps to `.notdef`.
- **`font.glyph_blank`:** a glyph with no outline, unless the character is white space or of category Zs, Cf, Mn, Me or
  Mc.
- **`font.glyph_mismatch`:** `mismatch`'s four tests, with phase 1's calibration (compatibility characters, the same
  letter, the base, ı ȷ ĸ ð đ folded). A face on D17's list isn't tested for a mismatch; `font.glyph_blank` still is.
- **The features** for test 4 are `ccmp`, `locl` and `rlig` always; `liga`, `clig`, `hlig` and `dlig` as
  `w14:ligatures` says; and `calt` under `w14:cntxtAlts`. Both are read from the resolver's properties (section 5.4).
- **The summary** names the tests that fired, as docx4j's does.
- **`font.embedded`:** one finding for each face part that some character's font resolves to, in the order first met,
  placed after `rsids`. Its subject is the font name. Its summary counts every such character, mapped by the face or
  not, since docx4j counts before it looks for the glyph.

**The Unicode data** the tests read: a character's general category (docx4j's two letters, punctuation and symbols
`P`), its simple upper and lower case, its name's first word, and NFKC and NFKD. Where these come from is D12. The
upper case is `CaseMapping`'s `UPPERCASE_RUNS`, read directly, since `CaseMapping.upper` maps by the run's language
(Turkish `i` to `İ`) and `base()` takes no language.

#### 2.6.3 The metafile (D5)

`InspectImages.metafileText(bytes)`:
- **The format.** A WMF where the bytes begin with the placeable key or a WMF header; otherwise an EMF.
- **The object table,** as GDI keeps it. A WMF object takes the lowest free slot, for the seven object records. An EMF
  font takes the slot its record names. A stock font is ANSI.
- **The code page.** The selected font's character set gives it, by INSPECTION.md's table.
- **A SYMBOL font.** A `META_TEXTOUT`, `META_EXTTEXTOUT` or `EMR_EXTTEXTOUTA` drawn with one is left out, since its
  bytes are the face's glyph codes. An `EMR_EXTTEXTOUTW` is kept whatever the font, since its text is UTF-16: docx4j's
  `emfText` tests only for glyph indices there, and the oracle agrees (`t == 84 or not symbol`).
- **A question about the rule, sent to the portfolio** (Jason, 2026-12-01: "widen the note and send it to the
  portfolio as a question with options (a) and (b)"). Three texts say a record drawn with a SYMBOL-charset font makes
  no line, with no exception for the W record:
  - INSPECTION.md's `image.metafile_text` row;
  - the WD's Pictures rule under REQ-902, which says a W record is UTF-16LE "whatever the font", then that a record
    drawn with a font of character set 2 makes no line;
  - REQ-904's `image.text` limitation, as docx4j's `Inspection` and this package's phase 1 state it.

  Both implementations are narrower. The limitation was added in docx4j CR-050's phase 3 and measured in Word only on
  an 8-bit record, case 72's `WMF72_SYMBOL`, drawn as Greek capitals. Its stated reason, "whose bytes are glyph codes of
  the face", fits only the 8-bit records. A W record under a SYMBOL font was never measured, and no fixture holds one,
  so the table doesn't decide it. The options:
  - **(a)** narrow the three texts to `META_TEXTOUT`, `META_EXTTEXTOUT` and `EMR_EXTTEXTOUTA`, as both implementations
    read it;
  - **(b)** leave out the W record too, and change docx4j and the oracle. Office tends to write a Symbol face's text in
    a W record as private-use code points, which are no more readable than the bytes. This should rest on a Word
    measurement.

  Phase 3 ports docx4j's code either way (D1). No row of the table depends on the answer.

  **Decided (a)** (Jason, 2026-12-01, asked in the portfolio session: "(a) Narrow the texts"). Only an 8-bit text record
  drawn with a SYMBOL-charset font is left out; an `EMR_EXTTEXTOUTW` drawn with one makes its line, its UTF-16 text as
  stored, unmeasured in Word. No code changes. The texts:
  - the WD's REQ-902 Pictures rule, REQ-904's `image.text` and case 72's sentence: the portfolio's WD 0.108 draft;
  - INSPECTION.md's row and docx4j's `Inspection.java`: docx4j-76's, told by the portfolio;
  - this package's `image.text` wording (`Inspection.mts`): changed the same day to the WD's, "an 8-bit text record
    (META_TEXTOUT, META_EXTTEXTOUT, EMR_EXTTEXTOUTA) drawn with a SYMBOL-charset font, whose bytes are the face's
    glyph codes". INSPECTION.md comes with the suite's next copy.
- **The records:** `META_TEXTOUT`, `META_EXTTEXTOUT`, `EMR_EXTTEXTOUTA` and `EMR_EXTTEXTOUTW`. A glyph-index record is
  left out.
- **The lines.** Trailing NULs are dropped. A line of white space only is left out, by Java's
  `Character.isWhitespace`, docx4j's rule. The oracle's Python `strip` also drops a no-break space; no row holds one.
- **The finding:** one for each part, as `image.svg_text`.

docx4j decodes with Apache POI's HWMF and HEMF code, its repackaged copy. That copy's parsing has not changed since
`69bcc29b7` (in 17.3.6) to `VERSION_17_3_8`'s head, but for drawing. How much of POI's reading this reader takes is D13.
The code pages are D11.

#### 2.6.4 In the walk

- **`loadFaces` runs where docx4j's does**, in `word()` after the page colour and before the bindings. It is async,
  since the font parts' bytes come through `InspectStore.bytes`. So `fontTests` stays synchronous in the paragraph walk,
  after `chars.private_use`, as `readProperties()` keeps the resolver synchronous.
- **The budgets are docx4j's.**
  - A face's bytes are a payload; past `limit.payload_bytes` the face is skipped.
  - The face is then read with what `limit.total_bytes` has left as its allowance, and its `held()` is charged.
  - `OverBudget` stops the inspection at `limit.total_bytes`.
  - `NotTrueType` is skipped `not_decoded`, and anything else `unreadable`.
- **A metafile is read in `imageText`**, its bytes a payload. A file the reader refuses is skipped `unreadable`.
- **The generated tables are imported when first needed**, with `await import(...)`, as `fragments.mts` imports
  parts. The Unicode table and the glyph names load when a face is read, and a double-byte code page when a record is
  decoded in it. So an inspection of a package with no embedded face or metafile loads none of them, and a bundler
  splits them off the editor's bundle.
- **Read-only.** A part's bytes are read as phase 1 reads a binary part: through `getBytes()`, kept in the part, and
  de-obfuscated in a copy. A save writes the same bytes.

#### 2.6.5 Tests

- **The table.** The 23 rows, by occurrence and field, so 227 rows compared. Then the claim (section 2.6.6).
- **docx4j's tests mirrored:**
  - `InspectTest.aHostileCmapCostsOneFacesBudget`;
  - `InspectCountsTest.aFaceHoldsItsMapCompactly`;
  - `InspectCountsTest.manyWideFacesReachTheTotal`, its inspection half (its counts are phase 4's).
- **The face held to docx4j's.** A harness in `test/java` writes out docx4j's `InspectFace` readings of the suite's 11
  probe faces (`support/inspect-fonts/`) and the fixture's 10 embedded faces:
  - every code point's glyph, and every glyph's code points in order;
  - the outlines, the advances, the names and `named()`;
  - the substitutions under each feature the face's `GSUB` names, alone, and under all of them together (not each of
    the 32 sets the walk can ask for);
  - `held()`.

  The harness is in package `org.docx4j.model.text`, since the class is package-private, and runs against the 17.3.6
  release the pom resolves. The comparison is exact.
- **The metafile held to docx4j's.** docx4j has 80 metafiles under its resources. 22 hold text by the oracle's reading,
  and POI's fuzzing files are among the rest. Those holding text, and those POI refuses, are copied (under 1 MB) into
  `test/metafiles/` with a SHA-1 manifest. The same harness writes out docx4j's `metafileText` answer for each: its
  lines, or that it throws. The comparison is exact, but for the differences D13 lists.
- **The code pages (D11).** Each generated table is held to the JDK's by its generator's `--check`, its undefined
  pairs' shapes included. A record in each page is decoded from a built metafile, among them pairs of each shape and a
  lead byte at the record's end.
- **The Unicode table (D12).** It is held at generation to JDK 21's `Character.getType`, `getName` (its first word) and
  `toLowerCase` over every code point, and the result is recorded in the table's header.
- **What needs a JDK is run by hand**, as `npm run generate:fonts` is: the code pages' generator and `--check`, and the
  Unicode table's hold to JDK 21. CI runs the tests over the committed tables, as for the case mapping.
- **Read-only and never fetching.** Those tests take the faces and metafiles: the font parts stay untouched, and the
  save is the same.
- **Outside the tests,** as docx4j's phase 1 calibrated D18:
  - the 97 embedded faces of the layout-fidelity corpora (`~/fidelity-real`, `-real2` and `-real3`, read in place,
    never committed) read here as docx4j reads them;
  - D18's tests finding nothing in a face as its foundry made it;
  - every document under `test/` that loads inspected without a failure, its save unchanged.

#### 2.6.6 The claim

At phase 3's end:
- **The adapter advertises** REQ-901, REQ-902 and REQ-904 to REQ-907, with `html reader absent`.
- **The runner applies WD 0.106's REQ-1204 sentence** (the portfolio's `12264ea`). While the engine doesn't advertise
  the statement, a matched finding's expected address pends: on REQ-511 for a `chart:` or `smartart:` segment, on
  REQ-512 for `object:`, and on REQ-513 for `altchunk:`. The finding's other fields are still compared, and the pending
  addresses are counted for each fixture. That is section 2.4's seven.
- **REQ-903 is phase 4's**, so the counts check stays pending.
- **The pinned counts** in `text-extraction.test.mjs` move on purpose: every `phase0/` inspection row stops pending on
  the inspector. The new counts are measured and recorded when the phase lands.
- **D9:** the release can follow.

## 3. Tests

- **The suite, REQ-1204.** The runner already has the hook: `conformance.mjs` calls `engine.inspect(fixture)` and
  `counts(fixture, output)`, compares by occurrence, then field by field, then the status, and honours the capability
  column. Its own tests hold that comparison. The adapter implements the two hooks and advertises REQ-901, REQ-902 and
  REQ-904 to REQ-907, with `html reader absent`, at phase 3's end, and REQ-903 at phase 4's. Before then, each phase's
  tests compare the kinds it builds with the table's rows of those kinds, by occurrence and field, so a phase is held
  to the oracle as it lands. The 18 `html reader present` rows stay pending, as now.
- **Read-only.** Before and after `Inspect.of` on every fixture:
  - a save is byte for byte the same;
  - no untouched part has become unmarshalled;
  - a live part's tree is deep-equal (`plain()`).
- **Never fetching.** `globalThis.fetch` and `XMLHttpRequest` replaced by throwing stubs while every fixture is
  inspected, the HTML and MHT chunks with external images and stylesheets among them.
- **Inspection adds nothing to extraction.** Every fixture's text, Markdown and block model are identical with the
  inspector's address record on and off, and, from phase 4, with `inspect: true` and off, but for the metadata's
  `inspect` entry.
- **The editor's view.** A package wrapped as `textPackageOver` wraps it, its main part reading an edited tree: the
  findings are the edited tree's, at its paths, including those the inventory reaches by relationship (D2), and the
  package's own part is still untouched afterwards.
- **docx4j's own tests mirrored** where they test the inspector apart from the suite: `InspectTest` (among them CR-050
  section 3's bounds: 2,000 chunks of 40 KB built as the test runs, one payload over 16 MB, the findings limit, the
  skipped list's 1,000; and the nested locations, two embedded documents holding one part name), `InspectRangesTest`,
  `InspectCountsTest` (phase 4) and `InspectOnOffTest` (phase 4), at the 17.3.7 tag. Not mirrored:
  `AltChunkHtmlInspectTest`, which needs an HTML reader, and `InspectionReportTest` (section 7). Which of
  `InspectTest`'s cases each phase takes is read in phase 1.
- **Membership and counts.** Each finding's group under the table's six outputs. The counts are unchanged by
  re-splitting a fixture's runs.

## 4. What changes for existing users

Nothing in extraction's output: no reading changes, and the text model's record is internal. The new exports are
`Inspect`, `Inspection` and `InspectFinding` and their types. From phase 4, a result read under `inspect: true` carries
`metadata.inspect`; the default is off.

## 5. Phases

- **Phase 0: the suite at the 17.3.7 release.** The copy CR-012 section 24.7 already says the next copy takes (docx4j's
  cases 83 to 85), made by `scripts/copy-text-extraction-suite.mjs` from the tag. Rows of other statements that it
  brings are CR-012's, reported there, pending or passing as they stand. The pinned counts move on purpose.
- **Phase 1: the frame, the inventory and the payloads:**
  - `InspectPackage`, the snapshot and its paths, and the location;
  - `Inspection` and `InspectFinding`, membership and groups (REQ-905), identity for parts and relationships
    (REQ-906);
  - the bounds, status, skipped and undecided entries, and the limitations;
  - section 2.3's phase 1 kinds;
  - the chunks' tag scanner (D6) and the embedded packages one level deep.
- **Phase 2: the stories:**
  - the walk of every stored story and branch before selection;
  - section 2.3's phase 2 kinds, and run identity and merging (REQ-906);
  - the `Extractor`'s record and the addresses (D7).

  For the editor, this is the phase that makes the inspection useful.
- **Phase 3: the new readers** (designed in section 2.6, done in section 5.5; docx4j CR-050 phase 7 followed in
  section 5.6). The embedded face (D4) and the metafile's
  text records (D5), with D11 to D13. The adapter then claims
  REQ-901, REQ-902, REQ-904 to REQ-907 and REQ-1204, D7's rows pending.
- **Phase 4: the counts (D8).**
  - `inspect: true` in `TextOptions`, and `metadata.inspect` in a result read under it;
  - REQ-903 claimed, and `text.formatting_join`'s `dpp/` rows;
  - the inspector class of section 12.1 then claimed but for D7's rows, which follow CR-012's 5c and 5d.

Hand-offs:
- to the editor, at the release D9 names;
- to the portfolio, the registry and the WD's NOTE on implementations;
- to docx4j-python, for its note.

### 5.1 Phase 0 done (2026-11-30)

Jason, 2026-11-30: "start CR-036 phase 0". The suite is copied from the 17.3.7 tag (`6bd641973`) by
`scripts/copy-text-extraction-suite.mjs`: 428 files, `test/text-extraction/README.md`'s provenance. Nothing in `src/`
changes.

- **More than section 1 counted.** Section 1 named cases 83 to 85 and the inspection table's rows. The copy also brings:
  - the HTML reader's second set of goldens;
  - three directories with tables of their own, `broken-part/`, `part-not-read/` and `compact/` (49 documents);
  - the two namespace files.

  All of it is CR-012's, reported in its section 30. `revisions/` is unchanged.
- **The inspection table** now has the opaque fixture's three rows and its status row, and case 63's two rows at its
  Fallback. Every inspection row still pends on the inspector, as before: 251 rows wait on REQ-901.
- **The copy script** also copies `traversal-namespaces.txt`, which docx4j split from `understood-namespaces.txt` at
  `824565363`. It takes either file only where the commit holds it, so a copy at an earlier commit still works.
- **The runners take docx4j's changes:**
  - `conformance.mjs`: the `default_language` scenario is REQ-607's, as in `ExtractionConformance`.
  - `agreement.mjs`: `ViewAgreementTest`'s five refused files, `REFUSED`, are left out.
  - `agreement.mjs`, one departure: a comparison whose copy the content API refuses is `refused`, not compared. These
    are files whose styles or numbering part cannot be read; the refusal is CR-001 section 26's, kept by CR-012 section
    28. docx4j's `acceptAllRevisions` reads such a package, and this package's walk reads it too, as absent. Without
    the outcome, the runner would stop at the first such file.
- **The pinned counts** (`text-extraction.test.mjs`):
  - **Cases.** 85, of which 33 are additions.
  - **`phase0/`.** 1,812 rows: 801 pass and 1,011 pend, against 1,772, 795 and 977. Case 85's six `alt_text` rows pass
    (REQ-514). Cases 83 and 84 pend on REQ-512 (`embedded: true` is refused). Their inspection and counts rows pend on
    the inspector. REQ-1203's 24 include the second set's 12.
  - **`dpp/`.** 192 rows, unchanged.
  - **`broken-part/` and `compact/`,** run as they stand, newly: 456 of 1,317 and 189 of 216 rows pass. The rest wait
    on statements not claimed (CR-012 section 30).
  - **The goldens test** compares the 12 default goldens as before. It asserts that the other 12 are the second set,
    which this package can't cut without an HTML reader.
  - **The agreement test.** 82 text-extraction documents, against 38. Eight are refused in all four readings, pinned
    by name. The other 74 agree, with the 174 revisions fixtures.
  - **REQ-306.** `understood-namespaces.txt` is `UNDERSTOOD_NAMESPACES`, the 114, in order, and
    `traversal-namespaces.txt` is `TRAVERSAL_NAMESPACES`, the 118.
- **Against docx4j's own reports.** The rows match docx4j's in the same order: `phase0/` 1,812 of 1,812 and `dpp/` 192
  of 192. docx4j's reports are `docx4j-core-tests/target/text-extraction/`, run at `e10905fda` on `VERSION_17_3_8`,
  whose suite is the tag's.
- **Since then (CR-012 section 31, 2026-12-01).** Resolve-all reads the eight files, so the `refused` outcome is gone and
  all 82 are compared. Three of `broken-part/`'s labels are claimed, so 564 of its rows pass.

### 5.2 Phase 1 done (2026-12-01)

Jason, 2026-12-01: "start phase 1". Ported from docx4j 17.3.7's `Inspect`, `Inspection`, `InspectFinding` (with `Visible`,
`Reveal` and `Group`), `InspectRun`, `InspectXml`, `InspectPackage`, `InspectPayloads` and the inventory half of
`InspectWalk`. Nothing in extraction changes.

- **What is built,** in `src/model/text/`:
  - `Inspect.mts`: `Inspect.of(pkg)`, the `InspectPackage` input (D2), and the main part read after the walk
    (`part.unexpected_root`, `unreadable`). Before the walk, the load's findings are skipped entries, as docx4j's
    `getLoadFindings()` are: a duplicate entry, the main parts, a relationships part read by local name or read short.
    So is a custom XML store that can't be parsed.
  - `Inspection.mts`, `InspectFinding.mts`: the result, the finding, the location, the reveal, membership and the groups
    (REQ-905), the counts, and REQ-904's ten limitations.
  - `InspectRun.mts`: the budgets (REQ-907), the skipped and undecided entries, the early findings and their places.
  - `InspectXml.mts`: canonical paths under WD Table 9.1's prefixes, and the snapshot (D3). A typed part is marshalled
    through the objects facade with normalising off and no report callbacks, each element linked to its object by
    `onElement`, as CR-006's binder links them. The objects it reports are counted against the element budget as they come.
  - `InspectStore.mts`: docx4j's `InspectPackage`, renamed since the input type takes that name.
  - `InspectWalk.mts`: what Office would run or fetch, found first and placed later; the settings' `doc_vars`,
    `settings.update_fields` and `rsids` in their place after the stories; the inventory; the chunks; the embedded
    packages one level down; an embedded workbook's and presentation's kinds.
  - `InspectPayloads.mts`: the tag scanner (D6), a chunk's decoding, an MHT's HTML parts, and a zip payload's bytes
    counted as it inflates.
  - `XmlPart.readTypedElement()`, public: `readContents()` with its root's name, for a reader that marshals what it reads.
- **Read-only.** Every typed part is read through `readContents()` (or `readTypedElement()`, the same read). The main
  part's contents are always read through `getMainDocumentPart()`. A DOM part is parsed without being adopted. A binary
  part's bytes come from `getBytes()`, which keeps them in the part, as `MarkdownExporter`'s read of a picture does; a
  save writes the same bytes.
- **Against the table.** The six fixtures' rows of phase 1's kinds, and of `hyperlink.web`'s relationship form: 55 rows,
  every field docx4j's. Five addresses pend on REQ-512, named by their `object:` segments (D7): case 53's hidden slide,
  case 57's two hidden sheets, case 66's hidden row and column. The sixth embedded row of section 2.4 is a phase 2 kind.
  Every fixture's status and skipped entries are docx4j's, without an HTML reader. The table's undecided entries (one
  fixture's three) are phase 2's.
- **docx4j's `InspectTest`,** mirrored where phase 1 reaches:
  - `nothingIsFetched`: chunks, an embedded document's chunk, an external relationship. The fields are phase 2's.
  - `theAnonymisersInventoryIsFound`: 19 parts, as docx4j's.
  - The bounds: the total bytes, a payload, the findings, the elements at a budget of 500, the skipped list. The findings
    limit is reached with 10,200 external hyperlink relationships, where docx4j uses hidden runs (phase 2).
  - `nestedLocationsNameTheirPackage`: its macro half.
  - `rsids`; `membershipOnTheFixtures`: its inventory half; `chunkEncodingsAndScriptURIs`; `theTagScannerIsLinear`;
    `theTagScannerAgreesWithJsoup`, jsoup's answers written out; `limitationsAreStated`.
  - Not yet: `membershipFollowsTheOptions`, `countsSurviveSplitRuns`, `rowAndCellMarksDecideMembership`,
    `placeholderContentNeedsPlaceholders`, `notesReferencedFromHeaders`, `smartArtDataTheDrawingDoesNotShow` (phase 2);
    `aHostileCmapCostsOneFacesBudget` (phase 3).
- **More than the table.** The other tests:
  - `inspectionChangesNothing`'s three halves on the six fixtures: a save entry for entry the same, no untouched part
    unmarshalled, a live tree deep-equal.
  - `fetch` and `XMLHttpRequest` throwing while the built document and the six fixtures are inspected.
  - The editor's view, a proxy as `textPackageOver` makes it. Its main part's tree lacks the paragraph holding case 66's
    workbook, so the object and its row and column aren't found, and the package's own part stays untouched (D2).
  - `w:updateFields` placed with the settings, and `off` read as Word reads it.
  - Outside the tests: every `.docx` and `.docm` under `test/` that loads (1,477 of 1,502) is inspected without a failure,
    and each saves entry for entry as before (the run, its loads and saves included, took 20 s).
- **The adapter** has the runner's `inspect` hook and `inspectionRow`, docx4j's `TextsAdapter.row`. It doesn't advertise
  REQ-901 until phase 3's end (section 3), so the suite's counts don't move: every inspection row still pends.
- **Departures:**
  - An embedded package's zip is counted through fflate's streaming `Unzip`, 1 KB of compressed bytes at a time, where
    docx4j reads a `ZipInputStream`. Both read the local entries in order and count the bytes as they inflate.
  - docx4j records an unreadable custom XML store at the load. Here a store whose `parseDocument()` throws is one.
- **Found on the way:**
  - Word relates an ink part as custom XML (`relationships/customXml`, `application/inkml+xml`), and this package's
    registry, deciding by the relationship, makes it a `CustomXmlDataStoragePart`. The inspector decides by content
    type, so the part is `ink`, as in docx4j. A test telling parts by class has to say so.
  - The objects facade's marshal prints a console warning where an `mc:Ignorable` names an undeclared prefix (CR-030's
    files). The inspector's snapshot prints it as a save would. Nothing to change here.
  - A save's zip carries the time of the save, so two saves can differ across a 2-second boundary. The tests compare
    entries.
- **For phase 2.** Under `mcePreprocess: true` a load takes out each `mc:AlternateContent`, and this package keeps no
  record of it, where docx4j's `InspectXml.restore` puts each back from the load's record. So such a load's unselected
  branches can't be inspected. D10, decided the same day: a skipped entry, the inspection `PARTIAL`.

### 5.3 Phase 2 done (2026-12-01)

Jason, 2026-12-01: "start phase 2". Ported from docx4j 17.3.7's `InspectWalk` (its story half), `InspectRanges`,
`InspectAddresses` and `InspectImages`' SVG reader, with the `Extractor`'s record. Nothing in extraction's output changes.

- **What is built,** in `src/model/text/`:
  - `InspectWalk.mts`: the walk of every stored story before any selection, in docx4j's order. The main document, then each
    header and footer by part name (`header_footer` where a section uses it, else `story.unused`), each note (`note` through
    its best reference, REQ-905's ranking, else `story.unused`), each comment (`comment` where anchored, else
    `story.unused`), the glossary's entries, the revision authors, the settings' kinds, then `value.out_of_range` over every
    WordprocessingML part. In each story: the unselected branches (`mce.branch`), the paragraphs' hidden, web-hidden,
    near-background and tiny text and the four `chars.*` kinds, merged across adjacent runs (REQ-906), `text.formatting_join`,
    the fields (`field.code`, `field.external`, the field form of `hyperlink.web`, `fields.auto_update`,
    `fields.print_update`), the drawings (`shape.*`, the alt text, `watermark`, `chart.cached`, `smartart.data`,
    `image.svg_text`), the controls (`sdt.stored_surface`, `sdt.placeholder`), the deleted and moved-from text, and the
    collapsed headings. The undecided entries are docx4j's: `background.indeterminate`, `position.indeterminate`,
    `position.no_section`.
  - `InspectRanges.mts` and `wordIntegerStorage.generated.mts`: `value.out_of_range` by docx4j's table, copied row for
    row from the 17.3.7 tag by `scripts/generate-word-integer-storage.mjs` (118 rows; `--check` compares).
  - `InspectImages.mts`: an SVG's `<text>` lines. A metafile is passed over until phase 3 (D5).
  - `InspectAddresses.mts`: each finding's address (D7), from one reading through the text model for each reveal the
    findings name.
  - The `Extractor`'s record (`sources`, `record()`, internal): each paragraph of a block's chain, a table, a bound block
    control read as its value, a WordArt shape and a drop cap's frame, to the first block made from it, as docx4j's
    `Extractor.sources` records them. It is undefined, and nothing is recorded, unless the inspector sets it.
  - `PackageTrees.read`'s `contentsOf` (internal): where a reading takes a story part's contents from in place of
    `readContents()`. An untouched part's `readContents()` gives a new private tree on every call, so the inspector's
    reading takes the trees the inspection marshalled, and a finding's element's object is the reading's (`InspectStore`
    keeps them, `treeOf`).
  - D10: the resolving pass records on each part how many elements it took out (`mceResolvedIn`, internal, in
    `src/opc/mce/preprocessor.mts`), and a part holding any is a skipped entry, **`mce.resolved`**, this package's own
    reason (`InspectReason.MCE_RESOLVED`). To tell the portfolio, for REQ-907's list.
- **Against the table.** Every row of the six fixtures but phase 3's kinds: 204 rows, every field docx4j's, the addresses
  among them, and every fixture's status, skipped and undecided entries. Seven addresses pend (D7, WD 0.106's REQ-1204
  sentence), named by their segments: case 34's `chart.cached` (REQ-511); case 53's hidden slide, case 57's two hidden
  sheets, case 63's hidden text in an embedded document and case 66's hidden row and column (REQ-512). That is section
  2.4's seven. Left for phase 3: `font.embedded` (10 rows), `font.glyph_mismatch` (7), `font.glyph_blank` (3) and
  `image.metafile_text` (3).
- **docx4j's tests mirrored.**
  - `InspectTest`: `membershipFollowsTheOptions`; `membershipOnTheFixtures`' stories half; `countsSurviveSplitRuns` (every
    run of one `w:t` or `w:delText` split, on the four fixtures, six options and three formats);
    `rowAndCellMarksDecideMembership`; `placeholderContentNeedsPlaceholders`; `notesReferencedFromHeaders`;
    `smartArtDataTheDrawingDoesNotShow` (its address pending on REQ-511); `theFindingsLimitStopsTheInspection` with
    docx4j's hidden runs; `nestedLocationsNameTheirPackage`'s hidden-text half (its address pending on REQ-512); and
    `nothingIsFetched`'s fields. Only `aHostileCmapCostsOneFacesBudget` is left, phase 3's.
  - `InspectRangesTest`, all five: one finding per attribute with Word's reading, adjacent runs merging, nothing logged and
    no warning added, the values held through a save and a reload, the styles and settings after the main document.
- **More than the table.**
  - The record changes no output: every document the text goldens read (444, `test/fixtures/` and
    `test/text-extraction/`), in the default reading and one with hidden text, the headers, footers, glossary, comments,
    field codes and the markup view, gives the same blocks, plain text and Markdown with the record on and off (888
    readings, 46,059 sources recorded).
  - The editor's view: the main document's findings are the edited tree's, after the deleted paragraph at its paths and
    addresses one block up.
  - D10: a resolving load of case 1's fixture gives no `mce.branch` in the main document and `mce.resolved` at it, the
    inspection `PARTIAL`; a document holding no `mc:AlternateContent` stays `COMPLETE`.
  - Outside the tests: every `.docx` and `.docm` under `test/` that loads (1,477 of 1,502) is inspected without a failure,
    none in over 3 s, and each saves entry for entry as before (the run, its loads and saves included, took 42 s).
- **Departures, and corrections to section 2:**
  - **Properties** are read as docx4j's walk reads them: its own layering of the styles part's DOM (document defaults,
    table style, paragraph style, character style, the run's own; the last layer's element, no toggle arithmetic), not
    the `PropertyResolver` that section 2.2 named. The rules are docx4j's and the oracle's (D1), and docx4j's walk doesn't
    read its resolver either. No recorded reason was found for that, and the rule gives wrong answers; see the next item.
  - **For Jason, and sent to the portfolio (2026-12-01): the inspector's properties contradict the text model.** docx4j's
    CR-050 planned the walk on the text model's resolution (its section 1's table and section 2.1: "reuses the text
    model's property resolution (style-resolved hidden, effective run properties, table-style context)"). Its phase 0 wrote
    the contract and the oracle, which is Python and can't call docx4j's resolver, so `INSPECTION.md` gave a layering rule
    of its own, marked as one of phase 0's choices: "the last that sets it wins **(phase 0: no toggle arithmetic)**".
    Jason ratified all of phase 0's choices on 19 October 2026 (CR-050's rulings: "as recommended"), this one among them,
    so the rule is the contract's, not a placeholder (corrected the same day: this item first called it provisional).
    Its phase 1 record says the Java walk "is a port of `support/inspect_oracle.py`", so the walk took the rule over. No
    decision in CR-050 records a reason for leaving its own plan, and this port followed docx4j's walk. The table is
    written by the oracle, so a walk on the resolver would differ from it wherever the two rules do.
    - **A probe.** A paragraph whose style sets `w:vanish`, holding one run whose character style sets `w:vanish` too.
      `w:vanish` is a toggle property (ECMA-376 Part 1, 17.7.3), so the two cancel and the run is shown; the mark stays
      hidden by the paragraph style. This package's text model, on the `PropertyResolver`, includes the run's text under
      the default options. The inspector reports `paragraph.hidden`, `options: hidden: true`, group `omitted` under the
      defaults: it says the text is not in the output when it is, which REQ-905's membership is meant to rule out. Built
      in memory and read after a save and reload; not opened in Word, so what Word draws is the specification's statement,
      not a measurement.
    - **What else the rule misses:** `w:strike`, a toggle too, which `text.formatting_join` reads (`w:dstrike` is not one
      of 17.7.3's twelve; corrected the same day: this item first named it); a table style's conditional formats (CR-007's
      cell context, a header row's shading), which `text.near_background` reads; a theme colour, read as the stored `w:val`
      rather than the colour Word draws (CR-008 phase 2); and a property element whose attributes the resolver merges
      across layers (`w:rFonts`), which the walk takes whole from the last layer that has it.
    - **On the six fixtures** (measured 2026-12-01 for docx4j-76, which asked on Jason's word): every run of every story
      of the outer packages, its properties as the walk reads them against the `PropertyResolver`'s, with and without the
      cell context, and each paragraph mark's `w:vanish`. `w:vanish`, `w:webHidden`, `w:strike`, `w:dstrike`, `w:b`, `w:i`,
      `w:cs`, `w:rtl`, `w:caps`, `w:smallCaps`, `w:vertAlign`, `w:color`, `w:highlight` and `w:shd` agree on every run; an
      absent `w:sz` is 20 half-points in both; `w:rFonts` differs only in the `w:cs` slot of two runs, which no finding
      reads. The one table style (case 62's `ProbeShaded`) shades its cells as a whole, which the cell context gives too.
      So no row of the 17.3.7 table depends on the rule, and moving to the resolver would change none of them.
    - **This package's text model shares docx4j's extractor's gap:** it decides hidden text and the run formatting through
      `getEffectiveRPr` of the run's character style and the paragraph's style with no cell context, so a table style's
      run properties, its conditional formats among them, are in neither reading; the content API's reads pass the cell
      context (CR-007).
    - **Ruled** (Jason, 2026-12-01, as docx4j-76 reports it: "move the inspector onto PropertyResolver"). docx4j moves its
      walk's run, mark and paragraph properties to `getEffectiveRPr`, `getEffectiveParagraphMarkRPr` and `getEffectivePPr`,
      with the cell context in a table, keeping its own reading only where an element has no linked object or the resolver
      carries no such property (`w14:*`, `w15:collapsed`); it corrects `INSPECTION.md`'s rule and layer order, teaches the
      oracle the toggles and the attribute-wise merging, checks the table unchanged, and takes the probe as a unit test. This
      package follows when docx4j's commit lands: the walk onto the `PropertyResolver` (with the cell context and the colour
      resolver), the suite copied again. The text model's missing cell context, in both ports and docx4j, is not in the
      ruling; docx4j-76 puts it to Jason.
    - **Proposed:** keep docx4j's rule here for now (D1; the table is the test). docx4j and the contract to consider
      defining a property "in effect" as the text model's effective properties (the resolver with toggles, the cell context
      and the colour resolver), the oracle following. Then this walk moves to the `PropertyResolver` too: its elements are
      already linked to their tree objects (D3), so the change is contained.
  - **`value.out_of_range`** reads docx4j's word-integer-storage.tsv, which the oracle reads too, not the objects
    package's table that section 2.3 named. The tables are keyed differently (element and attribute there, type and
    property here), and docx4j's summaries are the TSV's. `test/inspect-ranges.test.mjs` holds the two together on every
    probe of docx4j CR-065's and CR-066's rounds: the same values out of range, part by part, and the same reading where it
    is a plain number. There is one difference, pinned. A `-1` in the seven attributes whose 65535 Word's own save writes
    as `-1` (`w:spacing`'s `before` and `after`, `w:pgMar`'s `left`, `right`, `header`, `footer` and `gutter`; the objects
    table's `maxWrittenAs`) is kept by the load (CR-017), and docx4j's table, and so this inspector, reports it, Word
    reading 65535. **Decided** (Jason, 2026-12-01): "the inspector is correct to report 65535 as out of range in those
    cases". docx4j's table stands, and the difference stays pinned as a deliberate one between the two surfaces.
  - A value is read as its digits, not a `BigInt` (the build's target is below ES2020): every bound is under 2^32, so a
    value of more than 15 digits is outside every range, and its residues are taken from its digits.
  - An SVG part's bytes for the payload budget are its bytes where it is binary, else what serialising its DOM gives.
- **Found on the way.** A `mc:AlternateContent`'s branch is selected as `mcBranchOf` selects it, through the objects
  package's `requiresNamespaces` on the linked objects, so the walk and the text model agree by construction (REQ-302).

### 5.4 The properties through the PropertyResolver, docx4j 99112e16c (2026-12-01)

Jason: "go ahead, follow 99112e16c". docx4j's CR-050 phase 6 (`99112e16c`, on `VERSION_17_3_8`, unreleased; Jason there:
"move the inspector onto PropertyResolver", "pass the cell context") moved its walk onto its resolver, and `9296d18b0`
recorded the portfolio's Word round toggle-w1 against it. docx4j-76 confirmed the two commits are the whole of it: no code
in `9296d18b0`, and nothing later that changes either. Section 5.3's proposal to keep docx4j's old rule is superseded.
The text model's half, the cell context, is CR-012 section 32.

- **The rule.** A run's, a paragraph mark's and a paragraph's properties come from the package's `PropertyResolver`:
  `getEffectiveRPr`, `getEffectiveParagraphMarkRPr` and `getEffectivePPr`, each with the `CellContext` of
  `PropertyResolver.tableContext` for a paragraph in a cell. A text box in a cell gets none (as `cellContextOf`), and
  each table's context is built once per walk. Each result is marshalled once, and the walk's reads (`prop`, `pPrProp`,
  `styleCollapsed`) take it as the only layer, so every call site stands. The consequences:
  - the 17.3.7 toggles combine across style levels (`w:dstrike` is not one);
  - `w:rFonts`, `w:shd` and `w:color` merge as the resolver merges them;
  - a table style's conditional formats reach a cell's text;
  - `w14:ligatures`, `w14:cntxtAlts` and `w15:collapsed` come with the catalogue.
  The layered reading of the styles part (`InspectStyles`) is kept only as a fallback: no styles part or an unreadable
  one, a chain the resolver refuses, or an element with no linked object. INSPECTION.md's new "Properties" section
  states the rule.
- **The resolver** is taken as the text model takes it (`PackageTrees`):
  - the package's own, where the main part has a styles part;
  - where only the numbering part can't be read, one of the inspection's own without it (CR-012 section 28);
  - none where there is no styles part (WD REQ-204) or it can't be read.

  docx4j's `resolverOf` gives null in that last case too.
- **Cell shading** is merged in three steps, each over the one before: the table style's own `w:tcPr`, then its
  conditional formats that apply to the cell in 17.7.6's order (`TableContext.applicable`), then the cell's own. The
  catalogue's `mergeShd` merges attribute by attribute.
- **Colours** are read as Word draws them (CR-008 phase 2, CR-015): `WordColors.resolve` over
  `WordColors.normalise`, in the document's `ThemeColors`. That is the resolver's `getThemeColors()`, else
  `ThemeColors.of(pkg)`. It covers a run's colour, run, paragraph and cell shading, and the page colour. A classic HTML
  colour name is now a colour, and a theme reference wins over the `w:val` beside it.
- **Theme fonts** are read through `themeFontOf` (docx4j's `ThemePart.getFont`), with the settings' `w:themeFontLang`. A
  theme reference wins over the name beside it, and the name is used where the package has no theme.
- **Departures from docx4j's code, not its answers:**
  - *The marshal.* docx4j marshals with JAXB inside `LenientInteger`'s report scope. Here it is the runtime's own
    marshaller (`getContextSync().createMarshaller`). That is synchronous, as the walk is, and it passes no report
    callbacks. It declares only `w`'s prefix: with the whole prefix table a marshal took 0.15 ms, with one 16 µs. Each
    distinct value is marshalled once, keyed by its content.
  - *What is read up front.* The resolver, the theme colours, the theme part and `w:themeFontLang` are read before the
    stories are walked, privately (`readContents()`), since the walk is synchronous. docx4j reads them lazily.
  - *The links.* docx4j adds `w:tr`, `w:tc` and `m:r` to `InspectXml`'s linked names. Here `onElement` links every
    element (D3), so nothing changes.
- **The suite** was copied again at `9296d18b0`. Only `INSPECTION.md` (the Properties section, and the rows that point
  to it) and `support/inspect_oracle.py` changed; the expected tables are unchanged. The manifest now names a commit on
  `VERSION_17_3_8`, unreleased, where it named the 17.3.7 release.
- **toggle-w1.** Its two probes and README are copied unedited to `test/toggle-w1/`, with a SHA-1 manifest. They come
  from docx4j's `styles/toggle-w1/` at `9296d18b0`; the round itself is the portfolio's, Word 16 en-AU, 24 cases, all
  silent. The inspector's `text.hidden` findings are Word's hidden tokens. On phase 2's reading T01, T08, T09 and T11
  were wrong.
- **Tests:**
  - `inspect-resolver.test.mjs` mirrors docx4j's `InspectResolverTest` (4);
  - `toggle-w1.test.mjs` mirrors `ToggleWordTest` (3: the text model's hidden runs, the inspector's, the resolver's
    strike, double strike and bold) and holds the manifest;
  - each fails on phase 2's code except the resolver's case, which tests the resolver alone (run against `HEAD`);
  - the table's 204 rows, its status, skipped and undecided entries are unchanged, as docx4j found its own.
- **Measured** over every `.docx`, `.docm` and `.dotx` under `test/` that loads (1,479), the old build against the new:
  - no inspection fails, and a save after inspecting is entry for entry the save before;
  - the findings move in 8 documents, each as Word reads the file:
    - `near_background` on runs whose `w:color` is a colour name Word draws: `check60/60-runprops.docx` and four of
      `runprops-word365/`'s colour probes (`lime`, `aqua`, `gold`, `cyan`, `yellow`, `white`, `lightgrey`, ...);
    - on `theme-colors/`'s `tc-p1-precedence.docx`, where a theme hyperlink wins over a stored `00FF00`;
    - on `tc-p2-colour-map.docx`, where the settings' colour map swaps `text1` and `background1`;
    - `text.hidden` on `toggle-w1/tg1-styles.docx`, which now has Word's answers.

### 5.5 Phase 3 done (2026-12-01)

Jason: "build phase 3". Section 2.6 as designed, with D11 to D13 as decided. Two pieces, the code pages (D11) and the
metafile reader with its harness (D13), were built by two agents in worktrees and merged here, then held to docx4j
again here. Every answer below is docx4j 17.3.6's from Maven Central (its `docx4j-core` jar's SHA-256 begins
`712f549dcbf57df8`), whose `InspectFace`, `InspectImages` and POI parsing are `9296d18b0`'s. `~/.m2` holds a locally
built 17.3.6 (`d8e9d08d`); the face harness gives the same answers with it.

- **The face (section 2.6.1).** `InspectFace.mts`, docx4j's class line for line: its 32-bit reads signed (`getInt32`), a
  sum or an offset cast to `int` wrapping (`| 0`), a read past the bytes a `RangeError` read as "a truncated font"
  (`FaceUnreadable`), `NotTrueType` and `OverBudget` as docx4j's. Departures in code, not in answers:
  - `map()`'s keys pack a code and its pair's index in a double, exactly, where docx4j packs them in a `long`; the
    inverse packs glyph, place and index in 52 bits;
  - a directory record past the bytes is "a truncated font" here and a `StringIndexOutOfBoundsException` in docx4j
    (its `catch` takes only `ArrayIndexOutOfBoundsException`): both are `unreadable` in the walk;
  - `glyphCount`, `mappedCodePoints()` and `featureTags()` added, for the comparison with docx4j's readings.

  The de-obfuscation is `deobfuscate()` beside it, in a copy.
- **The tests (section 2.6.2).** `InspectGlyphs.mts`: `mismatch`, `base`, `sameLetter`, `script`, `category` and
  `named()`, docx4j's, over the generated tables. `isSpace` in the face tests reads the table (Java's `isSpaceChar` at
  15.0), as docx4j's does; phase 2's own `isSpace` is unchanged. The uppercase is `CaseMapping`'s, through its
  `upperOf`, now exported.
- **The glyph names.** `scripts/generate-glyph-names.mjs` writes `glyphNames.generated.mts` from agl-aglfn at
  `4036a9ca80a62f64f9de4f7321a9a045ad0ecfd6`: 4,281 and 201 entries, 81 KB, the BSD notice in its header.
  `zapfdingbats.txt`'s notice, read when fetched as section 2.6.1 asked, is BSD-3-Clause too, the same as
  `glyphlist.txt`'s. No name is in both lists. `--xmlgraphics` holds the entries to xmlgraphics-commons 2.12's jar:
  the same, in the same order. docx4j's own `named()` is held on 50 names, signed `parseInt` cases among them
  (`uni-001` is U+FFFF): no difference.
- **The Unicode table (D12).** `scripts/generate-unicode-letters.mjs` writes `unicodeLetters.generated.mts` from
  UnicodeData.txt 15.0 (the case mapping's SHA-256) and Blocks.txt (an unnamed range's block, by Java's name):
  - 3,657 category runs;
  - 182 lowercase runs (1,433 code points);
  - 294 name runs of 180 words;
  - 48 KB in all.

  Each generation runs `scripts/UnicodeLetters.java` and holds every code point to the JDK on the path, OpenJDK
  21.0.12.1: no difference.
- **The code pages (D11).** `scripts/generate-code-pages.mjs` (with `scripts/CodePages.java`) writes
  `codePages.singleByte.generated.mts` (13 KB) and one module per double-byte page: windows-31j 19 KB, x-windows-949
  25 KB, x-Johab 22 KB, GBK 28 KB, x-windows-950 25 KB, 118 KB in all, under the 300 to 400 KB estimated.
  `codePages.mts` reads them.
  - **Shapes.** Every page fits a model over a lead byte and the byte after it. Each entry is Java's characters for the
    pair and the bytes it takes. The model is held to Java on every pair of all 16 pages, and the built decoder on
    1,291,640 strings, 71,414 of them UTF-16LE.
  - **POI's call** is `new String(byte[], Charset)`. `WmfTextOut` decodes bytes cut to its length; the others decode
    the record's bytes, then cut the text to its count in UTF-16 units. The reader makes that cut.
  - **Departures from D11's text:**
    - The single-byte module is imported when first needed, as the double-byte ones are, not loaded always.
    - UTF-16LE is decoded by hand, since `TextDecoder` is not Java's. Java keeps a byte order mark, and reads a high
      surrogate with the unit after it as one malformed sequence: `A\uD800B` gives `A\uFFFD` in Java, where
      `TextDecoder` gives `A\uFFFDB`. The metafile agent found this too, on a built EMF, against docx4j.
    - `--check` holds the tables to the JDK only, not also to Unicode's copies of Microsoft's tables. The JDK's
      differ from those on purpose: GBK's euro sign, and 949's and 950's EUDC rows.
    - Only the 17 names are taken. Java's aliases (`MS932`, `Shift_JIS`) are refused; POI never passes one.
  - **The sources' notices,** read before generating as D11 asked (each generated header records its provenance):
    - OpenJDK 21u's `make/data/charsetmapping/*.map` carry no licence header, only provenance comments. `MS949.map`
      and `MS950.map` say they come from Microsoft's tables on unicode.org, modified; `Johab.map` from unicode.org's
      JOHAB.TXT; the single-byte ones say "Generated from MS125x.java".
    - The installed JDK's `legal/` gives GPL v2 with the Classpath exception.
    - Unicode's MICSFT tables carry no terms of their own. unicode.org's Terms of Use put `/Public/` under Unicode
      License v3.
    - JOHAB.TXT carries Unicode's notice ("freely use ... as long as this notice remains attached").
    - Apple's ROMAN.TXT carries Apple's copyright and no grant.
- **The metafile (section 2.6.3, D13).** `InspectImages.metafileText`, with POI's framing and its reading of the text,
  font, select and delete records ported from docx4j's copy; the line references are in `test/metafiles/README.md`.
  - **docx4j's 80** are tracked at `VERSION_17_3_8`'s head. Of them, 29 under `metafiles-1bit/` came after
    `9296d18b0`. Every file's outcome here is docx4j's:
    - docx4j finds text in 21 files (13 distinct) and refuses 10 (8 distinct);
    - section 2.6.5's "22 hold text" was the oracle's count, since docx4j refuses `61294.emf` (`anon/probe.emf`) and
      `61338.wmf`;
    - three of the refused files fail here at a later record than POI's, because POI refuses at a record this reader
      skips by its size (D13): a `META_DIBCREATEPATTERNBRUSH`'s brush style, an `EMR_BITBLT` and an `EMR_ALPHABLEND`.
      The test names both reasons.

    The 21 distinct files with text or refused are copied to `test/metafiles/` with a SHA-1 manifest, and docx4j's
    answers for all 80 are beside them.
  - **74 built cases** (`test/metafiles/build.mjs`), each run through docx4j:
    - the object table, SYMBOL (decided (a)), `ETO_GLYPH_INDEX`, the line rule, `META_EXTTEXTOUT`'s rectangle and pad
      byte, a record past its size, the end records, an unknown type and an unpaired surrogate;
    - for each character set the WD's table names (but SYMBOL) and one it doesn't, a `META_TEXTOUT` and an
      `EMR_EXTTEXTOUTA` holding every byte from 0x80 to 0xFF before four trails and a lead byte at the end.

    All are docx4j's but D13's two, a record of another kind that POI refuses for its contents, which is read past
    here.
  - **The fixture's cases 72 to 74** are docx4j's lines and the table's counts.
- **The walk (section 2.6.4).** `loadFaces` runs after the page colour and before the bindings. `fontTests` runs after
  `chars.private_use`. `font.embedded` comes after `rsids`, and the metafile branch is in `imageText`, each as docx4j
  has it. The reader, the tests and every generated table are dynamic imports (the built `InspectWalk.mjs` imports none
  of them statically). `codePages.mts`, 8 KB, comes with `InspectImages`.
- **The harnesses.** `test/java`'s `FaceHarness` writes `test/inspect-faces/docx4j-faces.json`:
  - the readings of the suite's 21 faces;
  - docx4j's font findings of the fixture, summaries included;
  - `named()` on 50 names.

  `MetafileHarness` writes `test/metafiles/docx4j-answers.json` and `docx4j-built-answers.json`. Both are in package
  `org.docx4j.model.text`, and both are in `test/java/README.md`.
- **The claim (section 2.6.6).** The adapter advertises REQ-901, REQ-902, REQ-904 to REQ-907 and REQ-1204. The runner
  applies WD 0.106's address sentence (`addressStatement`, which `inspect.test.mjs` now shares).

  The extraction's findings now carry the inspection's, by kind and selector, as docx4j's adapter makes them: a port
  of its `TextsAdapter.selector`. That is what the findings table's `inspect` rows read.
  - **phase0:**
    - 1,812 lines become 1,814, the runner's two address pends being the new lines;
    - 801 passing become 1,147, and 1,011 pending become 667;
    - three fixtures' inspections pass (`-external`, `-structure`, `-opaque`);
    - three wait on REQ-513 whole, since their tables hold rows of an HTML reader (the runner's rule, docx4j's):
      `extraction-probe.docx`, `-inspect` and `-html`. So the phase 3 rows are held by `inspect.test.mjs`, not the
      runner, and of section 2.4's seven addresses the runner meets only `-structure`'s two.
  - **dpp:**
    - 186 pass and 6 pend;
    - the two `text.near_background` rows pass;
    - `text.formatting_join`'s four rows wait on their own statement, which section 5 leaves to phase 4. They pass if
      it is claimed, measured.
  - `broken-part/` and `compact/` are unchanged.
- **Tests:**
  - `inspect.test.mjs` compares 227 rows, every kind's;
  - `inspect-faces.test.mjs` (8), new;
  - `metafiles.test.mjs` (14), new;
  - `code-pages.test.mjs` (9), new;
  - `text-extraction.test.mjs`'s pinned counts moved, as above.

  2,170 of 2,170 on Node 24, typecheck clean.
- **Measured over `test/`:** 1,480 `.docx` and `.docm` documents load. No inspection fails, and a save after an
  inspection is entry for entry the save before. Phase 3's findings occur only in `extraction-probe-inspect.docx`, its
  23.
- **The corpus (section 2.6.5)**, read in place, nothing committed.
  - **Where the faces are.** Section 2.6.5 put the 97 faces in `~/fidelity-real`, `-real2` and `-real3`. Those hold only
    4 embedded faces, in 2 documents of `-real3`, and docx4j's 861 documents weren't found. The `~/fidelity-*`
    directories hold 17,848 documents with embedded faces, 17,821 of them in `~/fidelity-cc`. That is 14,523 distinct
    faces once de-obfuscated (3.1 GB, extracted to a scratch directory).
  - **Every face.** Each was read by docx4j (`FaceHarness -Dcorpus`, every field digested) and here: all 14,523 alike,
    18,525,353 mapped code points among them, and 8 refused alike as `NotTrueType`.
  - **The documents.** The first document holding each face whose SHA-1 begins with `0` makes 835 documents. Each was
    inspected by docx4j at `17.3.8-SNAPSHOT` (its inspector `9296d18b0`'s, built that day; `FaceHarness -Ddocuments`)
    and here. In 832, the font findings (kind, location, excerpt, subject, summary, in order) and the faces' skipped
    entries are the same. The other three differ at the load, outside phase 3:
    - docx4j's zip-bomb limit (`Docx4j.properties`) refuses two;
    - this package refuses one whose footnotes part has a relationship to `NULL`.

    An earlier run against 17.3.6 was set aside, since that walk read properties as before `99112e16c` (section 5.4).
  - **D18's calibration doesn't hold here.** On these 835 documents, docx4j's tests and these alike fire:
    - `font.glyph_mismatch` in 30 documents of docx4j's run (31 here, where one more document loads that docx4j's
      zip-bomb limit refuses), mostly a Persian or Arabic face drawing ی (U+06CC) and ي (U+064A), ک and ك, or ۀ and ة
      with one glyph, which are one letter by design; the advance test fires on some Arabic and Myanmar letters too;
    - `font.glyph_blank` in 8, CJK faces among them.

    docx4j CR-050 recorded none in its 861. The rule is docx4j's, and this package follows it (D1). For Jason, and for
    docx4j and the portfolio (the first item below).
  - **Cost.** One document with an 11 MB `document.xml` takes 8.2 s and peaks at 2.3 GB of heap to inspect, against
    8.1 s and 2.2 GB on phase 2's build. That is the walk's cost, not phase 3's. Note it for the editor: Node's default
    4 GB heap ran out once when such a document followed others.
- **For Jason:**
  1. **D18 on a wider corpus.** docx4j's tests fire on Arabic-script letters that a Persian face draws with one glyph
     by design (ی and ي, ک and ك, ۀ and ة). `sameLetter` reads them as two letters: their bases differ, and their
     names' first word is ARABIC for both. The options:
     - (a) send it to the portfolio and docx4j as a finding, with the 36 documents, the fix being docx4j's (folding
       those pairs as `FOLD` folds ı and i), which the port then follows;
     - (b) leave the rule as it is.

     Recommended: (a). **Decided (a)** (Jason, 2026-12-01: "decision 1 as recommended"): sent to the portfolio and
     docx4j after the commit.
  2. **The code pages' provenance** is recorded in each generated header (the JDK, OpenJDK's `.map` files and their
     sources); no licence question was decided. The glyph lists' BSD notice is kept, as required.
  3. **Commit, and D9's release.** Phases 1 to 3 are in.

### 5.6 docx4j CR-050 phase 7 followed (2026-12-01)

Jason: "docx4j's d0566e30b, 13d12be39 and 4a59d6fe9 here as CR-036 section 5.6". docx4j answered section 5.5's first
item (decided (a)) with its CR-050 phase 7: the Persian fold (`d0566e30b`), then three changes from its reading of the 19
documents the fold left (`13d12be39`). Its `4a59d6fe9` narrowed the SYMBOL-charset text, as Jason ruled on section 2.6.3's
question ("(a) Narrow the texts"). All three are on `VERSION_17_3_8`, unpushed when read. Each change below is docx4j's,
ported line for line.

- **The fold (`d0566e30b`).** `InspectGlyphs`' `FOLD` adds Arabic yeh, kaf and teh marbuta, folded to Farsi yeh, keheh
  and ae: ي to ی, ك to ک, and ة to ە (U+06D5, which is ۀ's base, its hamza a mark). A Persian face draws each pair with
  one glyph by design, so `sameLetter` now reads them as one letter, either way round.
- **The slot (`13d12be39` (a)).** `slot(c, cs, hint, langEastAsia)`, exported from `InspectWalk` as docx4j's
  package-private `slot`. It gives:
  - `cs` for a complex-script character or a run with `w:cs` or `w:rtl` on;
  - `ascii` below U+0080;
  - `eastAsia` where `RunFontSelector.isEastAsiaSlot` gives it, from the run's `w:rFonts/@w:hint` and
    `w:lang/@w:eastAsia`;
  - `hAnsi` otherwise.

  `fontOf` reads the `eastAsia` slot's `w:eastAsia` or `w:eastAsiaTheme`, else `w:hAnsi`, as `RunFontSelector` does.
  Before this, every non-complex-script character from U+0080 was tested in `w:hAnsi`'s face. `chars.private_use`'s
  symbol-font exception reads `fontOf` too, as docx4j's does, so a private-use character under `w:hint="eastAsia"` is now
  judged by the East Asian font.

  `RunFontSelector.isEastAsiaSlot(cp, hint, langEastAsia)` is new public API here, docx4j's static of the same name
  (`@since 17.3.8`): it is true where `fontFor`'s 17.3.2.26 table gives the eastAsia font.
- **U+F020 (`13d12be39` (b)).** `blankByDesign(c)` in `InspectGlyphs` (docx4j's `InspectWalk.blankByDesign`) holds the
  blank test's exceptions, and U+F020, a symbol-encoded face's space, joins them. U+F0A0 is still tested, since Wingdings
  1 to 3 and Webdings draw a glyph there.
- **An Arabic letter's width (`13d12be39` (c)).** `oddAdvance(c, adv, unitsPerEm)` in `InspectGlyphs` (docx4j's
  `InspectWalk.oddAdvance`) is test 2. The 1.5 em bound no longer applies where the letter's script is ARABIC, but a zero
  advance is still flagged.
- **The SYMBOL text (`4a59d6fe9`).** `Inspection.mts`'s `image.text` limitation now uses docx4j's words. It names the
  `META_TEXTOUT`, `META_EXTTEXTOUT` and `EMR_EXTTEXTOUTA` records drawn with a SYMBOL-charset font, and says an
  `EMR_EXTTEXTOUTW` record is read whatever its font. The reader already worked that way (section 2.6.3, decided (a)),
  so no finding changes.
- **The suite** is copied at `4a59d6fe9`. Only `INSPECTION.md`, `support/inspect_oracle.py` and the manifest change. The
  expected tables don't: the regenerated oracle gives the same 245 findings.
- **Tests:**
  - `inspect-faces.test.mjs` mirrors docx4j's four new `InspectTest` cases: `persianFacesShareArabicLettersByDesign`,
    `eastAsianTextIsTestedInTheEastAsiaFace`, `aSymbolFacesSpaceIsNoBlank` and `anArabicLettersWidthIsNotTested`.
  - `fonts.test.mjs` mirrors `RunFontSelectorDispatchTest.theEastAsiaSlotIsFontFors`: `isEastAsiaSlot` against `fontFor`
    on every BMP character under four hints and four languages, 1,048,576 outcomes.
- **docx4j's answers.** docx4j-core was built from `4a59d6fe9` (`git archive` into a scratch directory, then `mvn -o
  package`; not installed, so the checkout and `~/.m2` are untouched). The harness records its jar as `493e89ea4275dd3f`.
  On the suite, `FaceHarness`'s output equals `test/inspect-faces/docx4j-faces.json` below the header: every face, the
  fixture's font findings with their summaries, and the 50 names. So the committed file, from the 17.3.6 release, stays
  as it is.
- **The corpus (section 5.5's 835 documents).** docx4j at `4a59d6fe9` (`FaceHarness -Ddocuments`) and this package agree
  in 832, on the font findings and the faces' skipped entries. The other three differ at the load, as in section 5.5.

  docx4j now flags 11 documents, `font.glyph_blank` in 7 and `font.glyph_mismatch` in 5, against 36 at `9296d18b0`. Of
  those 36, 29 are cleared, and 4 are newly flagged: WPS documents whose East Asian text is now tested in its own embedded
  subset, which lacks the glyphs. docx4j reads each of the 11 as a true finding (its CR-050 section 5, "Phase 7"): the
  TI-84 key faces (3), Zawgyi, Nudi, and 6 WPS documents.
- **Over `test/`:**
  - 1,480 documents load, and no inspection fails;
  - for each document a save accepts, the save after the inspection is the same as the save before, entry for entry;
  - the save refuses 4 documents before any inspection: CR-032's `broken-part-*-rels` files, refused by design;
  - only `extraction-probe-inspect.docx` embeds faces, and its findings are unchanged and docx4j's.
- **The WD.** The portfolio reports that WD 0.108 (uncommitted) carries the narrowed text, phase 7's four rules, and a
  NOTE on the 835-document finding.
- **Counts:** 2,175 of 2,175 tests pass on Node 24 (5 new), and the typecheck is clean.

### 5.7 A finding judged by the view's own formatting: docx4j 15ce88760 (2026-12-29)

Jason: "yes", to "do you want me to fix the inspector fault here, following docx4j's `15ce88760`?". The rule is WD 0.114's
REQ-905 (portfolio `41fbe9e`).

**The fault.** Since CR-012 section 33 the original view reads the formatting a tracked change recorded. The inspector still
judged every view by the formatting as it is now. So text hidden with tracking on was in the original view's text, and its
finding called it `omitted` there.

**The rule.** What is found doesn't change: a finding is still by the formatting as a person opening the file sees it. Whether
it is in an output (`isIn`, and so `group` and `counts`) is by the formatting that output's view reads:
- **Text hidden with tracking on** is `unseen` in the original view, and `omitted` in the accepted and the markup views.
- **Another finding in text that only the original view hides** (tiny text, say) is `omitted` there.
- **Text joined to another paragraph** has that paragraph's style, in the view that joins it.
- **A note** reached through a reference hidden in some views is in the others.
- **A hidden paragraph** (`paragraph.hidden`) is in a view where any of its text is: a run hidden there isn't, nor one the view's
  revisions take out (inserted, out of the original; deleted, out of the accepted; both, out of each).
- **`text.formatting_join`** is `info` only where the view's own formatting shows the parts apart: in Markdown and the blocks
  where they differ, in plain text where one is struck and the other isn't.

Text that was hidden and no longer is has no finding of its own, as in docx4j.

**The code**, docx4j's but for the last three:
- A need `hidden:` with the views it holds in, beside `hidden`, which holds in all three (`hiddenIn`, `needsHidden`,
  `metByDefault`, `revealView` in `InspectFinding.mts`).
- `ResolvedView.joinedInto`, and `InspectWalk.layers` with a view (`resolvedRunIn`), reading a view only where a tracked
  change bears on the run.
- The views are made part by part over the trees the inspection read, at the first run that asks (`storiesOf`, which
  `PackageTrees.stories` uses too). docx4j makes one of each for the package.
- In a package with no styles part, the original view reads the `w:rPrChange`'s `w:rPr`. docx4j reads the formatting as it is
  now there, so it still has the fault at `15ce88760`; reported, and fixed in its working tree the same day.
- `paragraph.hidden` leaves out a run its revision takes out of the view (`outOfView`). `15ce88760` counts it, so a hidden
  paragraph of inserted text is `unseen` in an original view that doesn't have it. Reported; docx4j made this rule in its
  working tree, and it is written here from its description, to be compared with its commit.

**How it was checked**
- docx4j `15ce88760`, its changed classes compiled over a scratch jar (CR-012 section 33.5), and this package inspected the same
  documents, and every finding's place, address, reveal, and group and `isIn` for each view and format were compared:
  - on 400 generated documents (hidden, struck, raised and tiny runs, tracked formatting, insertions, deletions, joins,
    styles, tables, controls, notes), 11,347 findings, all the same before the `paragraph.hidden` rule above, which moves 25, all of that kind; docx4j pushed
    both rules as `164b1f93b` later the same day, and against that commit all 11,347 are the same, and the document with no styles part;
  - on the documents of `test/fixtures` and `test/text-extraction`, the only differences are older ones: bound controls (docx4j
    CR-072), the addresses in charts and embedded packages (D7), and files one XML parser reads and the other doesn't.
- No finding of `test/fixtures`, `test/text-extraction`, `runprops-word365`, `check52` or `s17` moved from `e73c4dd`: 4,767 the
  same.
- On the generated documents, `isIn` was held to the plain text the text model writes, for hidden and tiny text and hidden
  paragraphs, 14,496 times (a hidden paragraph partly in a view left out). 27 were wrong, all in the first and third
  corners below; 37 before the `paragraph.hidden` rule.
- `inspect-by-view.test.mjs`: docx4j's four cases, and this package's own. 21 deliberate breakages of the new code were all
  caught.

**Known corners**, the same in docx4j, and reported to it. The first is pinned in the test:
- Text joined into a table's first cell is judged by its own paragraph's formatting, not the cell's.
- `revision.deleted` on a run that is also hidden says it is in the original view. This is older than the change.
- A note with two references is judged by the better one alone.

**Counts:** 2,548 of 2,548 tests pass on Node 24 (13 new), and the typecheck is clean.

### 5.8 `sdt.stored_surface` for every type of linked control (2026-12-30)

With CR-012 section 27, which has the text model read every type of linked control as Word shows it, this finding follows the
same rules (`InspectWalk.loadBindings`, by `showsText`, `shownValue` and `LinkedPlace`): it is raised exactly where the text
reads something other than what is stored. CR-012 section 27.6, and 27.9 for two cases where docx4j raises it and this doesn't.

### 5.9 A field with no end (2026-12-31)

A field its story never ends is no field, as in Word: its code is inspected as the text it reads as, and gives no `field.code` or
`field.external` (CR-012 section 36.9, docx4j `9b5305623`).

## 6. Decisions

| | Decision | Options | Recommended |
|---|---|---|---|
| D1 | The reference | (a) docx4j 17.3.7's inspector: its rules, names, order and statements, the oracle read beside it where the Java is long; (b) the oracle as the reference | (a). The parity rule is docx4j's answers, and the findings' order, which the editor shows, is docx4j's. The table is the test either way |
| D2 | The input | (a) `InspectPackage`, `TextPackage` widened, every XML part through `readContents()`, the main part always through `getMainDocumentPart()`; (a′) the same, but the main part read wherever the walk meets it, a host's view then having to answer its contents on every route (the editor widening its proxy to the parts and relationships); (b) `WordprocessingMLPackage` only | (a). The editor's `textPackageOver` passes with its edits unchanged, as it does for `Texts.of`, and an untouched part stays untouched |
| D3 | What the walk reads | (a) a marshalled snapshot of each tree, linked to its objects by CR-006's binder, normalising off, no reports (docx4j's `InspectXml`); (b) each part's source parsed and matched to the tree | (a). An edited part has no source to parse, and the links give the resolver's properties and the text model's addresses |
| D4 | Embedded faces (`font.*`) | (a) a TrueType reader of its own, docx4j's `InspectFace` ported (`cmap`, `glyf`, `hmtx`, `post` format 2, `GSUB` types 1 and 2), the `.odttf` de-obfuscation, and generated tables: Adobe's glyph list and, for the same-letter rule's script, the first word of each letter's Unicode name, from the `UnicodeData.txt` the case mapping is generated from; (b) a font library from npm (fontkit or opentype.js) as an optional peer; (c) not built, the three kinds' rows pending | (a). It reads only what the rules read, adds no dependency to a browser bundle, and fits REQ-907's charging. NFKC, NFKD and the general categories come from the runtime (`normalize`, `\p{…}`); a Unicode version differing from docx4j's JDK would show in the font rows. The glyph list's licence is checked before it is copied |
| D5 | Metafiles (`image.metafile_text`) | (a) a reader of the text records alone, as `InspectImages` reads them and as the oracle's stdlib-only reader (about 80 lines) does, with the WD's code-page table through `TextDecoder`; (b) not built, the rows pending, as this package recommended to docx4j on 2026-10-21 | (a). REQ-902 requires the kind, and the class can't be claimed without it. That recommendation came before the editor's request. `TextDecoder`'s WHATWG encodings cover the table but Johab (cp1361), which needs a decoder of its own or is a stated difference. Whether each decodes as the Windows code page does (Shift_JIS as cp932: case 72's ①) is checked in phase 3 against the oracle's rows, and on Node 18, 20, 22 and in a browser |
| D6 | HTML, XHTML and MHT chunks | (a) `html reader absent`: a tag scanner for scripts, event handlers and references (docx4j's fallback without jsoup), each chunk `not_decoded`; (b) a `DOMParser` where the runtime has one | (a). Under (b) a browser and Node would report differently. A reader, with what `display: none` hides, comes with CR-012's phase 5e |
| D7 | Addresses the text model can't give yet | (a) the `Extractor`'s record now; a finding whose container is a chart, SmartArt or an embedded package has no address until CR-012's 5c and 5d, and its row pends naming REQ-511 or REQ-512; (b) build CR-012's 5c and 5d first | (a). Seven rows' addresses wait, and every other field of theirs is checked. The WD doesn't settle it (the portfolio's reading, 2026-11-30): REQ-1204 pends a check only for the other environment, the table's own `pending`, or until all six statements are claimed, and REQ-1201's "a row that depends on a statement ... not yet built is pending" governs the REQ-1201 claim. If Jason rules (a), the portfolio drafts one sentence for REQ-1204, scoped to the field: a matched finding's `address` that depends on a statement not yet built (REQ-511, REQ-512) pends and names it, the row's kind, location and other fields still compared. Until then the inspector class can't be claimed with those seven addresses absent |
| D8 | REQ-903's counts in `Texts.of` | (a) in this CR, phase 4: `inspect: true`, docx4j's name, off by default (docx4j measured the walk at 0.73 to 0.83 of an extraction); (b) a later CR | (a). The editor doesn't need them, but the inspector class of section 12.1 does, and the work is small once `counts` exists |
| D9 | When it is released | (a) once phases 1 to 3 are in, so no kind is missing; (b) after phase 2, the face and metafile kinds named as missing in the release notes and in a statement of the inspection's own | (a). An inspection that says `COMPLETE` while unable to see a swapped glyph misleads on the one point the feature is for. Under (b) the editor's tab comes sooner |
| D10 | A resolving load (`mcePreprocess: true`), which takes each `mc:AlternateContent` out before unmarshalling, at every level, and keeps only its warnings (section 5.2) | (a) docx4j's record (`ResolvedAlternateContent`, its `InspectXml.restore`): the pass keeps each element it takes out with its place, and the inspector splices it back; (b) a part a resolving load took elements out of is a skipped entry, so the inspection is `PARTIAL`, the selected branches' findings at the resolved tree's paths; (c) an untouched part re-read without the pass, an edited one as (b) | (b). No caller here resolves (the editor never does, ED-009 D3), and docx4j's own default becomes `preserve` at 17.4.0. Under (b) the inspection never reads as clean at almost no cost. (a) is the most code for the least-used mode, and bigger than docx4j's, since this package resolves at run and paragraph level too. Under (c) the inspector's objects aren't the text model's, so the part's addresses fail |
| D11 | A metafile's code pages. D5 left "Johab and any page that decodes otherwise than Windows does" to phase 3 | (a) `TextDecoder`, as D5 says: Johab by a decoder of its own, and the single-byte pages' undefined bytes corrected to U+FFFD by a small table. The double-byte pages then read as the runtime's decoder reads them; (b) generated tables of what the JDK 21 charsets docx4j decodes with give: windows-31j, x-windows-949, GBK, x-windows-950, x-Johab and the eleven single-byte pages. `--check` holds them to the JDK. A table records Java's whole answer for each byte sequence, not only its mapping: an undefined pair decodes in several shapes (U+FFFD and the trail byte read again; one U+FFFD for both; two; a character then U+FFFD; in windows-31j 1,513, 140, 776 and 4,032 pairs of the range measured), and a lead byte at the end is one U+FFFD, so each entry records the bytes it takes. A double-byte table is imported only when a record needs it, and `TextDecoder` reads UTF-16 alone | (b). Measured 2026-12-01: every byte and every pair (lead 0x81 to 0xFE, trail 0x40 to 0xFE), JDK 21.0.12 against Node 24.15.0, and `euc-kr` on 22.23.4 too. **The single-byte pages** differ only where Java has no character: Java gives U+FFFD where Node gives the C1 control. That is 1 to 23 bytes a page, and none in 1256 or MacRoman. **`shift_jis`** agrees with cp932, ① (0x8740) included, but for 66 pairs from three control bytes (0x1A, 0x1C, 0x7F, which ICU's converter swaps), and 1,819 undefined pairs replaced differently. **`euc-kr`** in Node is EUC-KR without Windows' extension: 0x8141 is 갂 in Java and two characters in Node, and 11,460 pairs differ (the same in Node 22). **`gbk`** gives GB18030-2022's code points for 101 pairs where Java gives private-use ones (0xA3A0: U+3000 against U+E5E5), and its single byte 0x80 is € in Node, U+FFFD in Java. **`big5`** agrees with cp950 but for 4,094 undefined pairs replaced differently, and the single bytes 0x80 and 0xFF. **Johab:** `TextDecoder` refuses the label. Trail bytes 0x00 to 0x3F and 0xFF were not measured; the generator reads every byte after every lead. A browser's decoders follow WHATWG's tables, not ICU's (`euc-kr` is Windows' 949 there; `gbk` and `big5` are WHATWG's own); not measured here. So under (a) Node and a browser differ from each other and from docx4j; under (b) every runtime gives docx4j's answer. The cost is some 87,000 pairs, estimated at 300 to 400 KB of source in five modules, none loaded unless a record needs it, and some 8 KB for the single-byte table. The mappings' source notice is checked before generating, as the glyph list's was: the JDK's tables, or Unicode's copies of Microsoft's, which `--check` holds equal |
| D12 | The Unicode data the face tests read. D4 gave the categories and normalisation to the runtime | (a) one table generated from the `UnicodeData.txt` 15.0 the case mapping reads (the same SHA-256): docx4j's categories, the simple lowercase (the uppercase is `CaseMapping`'s `UPPERCASE_RUNS`, read directly, since `CaseMapping.upper` maps by language), and each letter's and digit's name's first word (an unnamed range by Java's rule, its block's name). It is held at generation to JDK 21. NFKC and NFKD come from the runtime; (b) the runtime's categories (`\p{…}`) and normalisation, the names' first words generated | (a). docx4j's tests run on JDK 21, Unicode 15.0. Node 22.23.4 and 24.15.0 here both report Unicode 17.0 (`process.versions.unicode`), and browsers vary. Under (b), a letter assigned after 15.0 is a letter to the runtime with no name in the table, and is tested where docx4j sees an unassigned code point: the answers move with the runtime, which CR-012's D4 ruled out for the case mapping. Under (a), the runtime's normalisation is still 15.0's for every 15.0 character (Unicode's normalisation stability policy), and a later character is `Cn`, so never tested. The WD's [UNICODE] reference asks for "the version an implementation documents": that is 15.0. Some 3,700 category runs, 300 name runs and 200 lowercase runs, about 35 KB, imported only when a face is read. Phase 2's white-space and digit tests keep the runtime's `\p{Zs}` and `\p{Nd}` |
| D13 | How much of POI's metafile reading the reader takes | (a) POI's, from docx4j's copy. **Its framing.** An EMF: its header record and its defined record types, an undefined id making the file unreadable; a record reading past its size refused; `EMR_EOF`, or a record header that can't be read, ending it. A WMF: its placeable and standard headers; a record type POI doesn't know, or knows with no reader, making the file unreadable (POI's two lists, `HwmfPicture`'s "unexpected" and "unsupported record type"); a record header that can't be read ending the reading with the lines before it, as POI logs and stops. **Its reading of the records the rule reads.** `META_TEXTOUT` decoded at exactly its length. `META_EXTTEXTOUT`'s rectangle read only where its options name one and the record has room; its pad byte decoded with the string, and the text cut to the record's count in characters. An EMF text record's bytes read from `offString` to its dx array or its end, decoded and cut the same way. Every other record is skipped by its size; (b) the oracle's reader: records by their size, the string's exact bytes, a malformed record ending the reading with the lines before it, never unreadable but for a header | (a), held to docx4j's answers on its 80 metafiles. The two agree on the fixture's three. On a malformed file, a `META_EXTTEXTOUT` whose pad byte isn't zero, or a rectangle with no room, the oracle and docx4j differ, and docx4j is the reference (D1). POI parses every record, so a file whose other records are malformed is unreadable in docx4j and read here. The measurement lists each such file, a stated difference |

### 6.1 Decided (Jason, 2026-11-30: "D4 to D9 as recommended", then "D1 to D3 as recommended"; 2026-12-01: D10, then "D11 to D13 as recommended")

- **D1 (a).** docx4j 17.3.7's inspector is the reference: its rules, names, the order of its findings and its
  statements. The oracle is read beside it where the Java is long, and the suite's table is the test.
- **D2 (a).** `Inspect.of` takes an `InspectPackage`, `TextPackage` widened by the parts and relationships. Every XML
  part is read through `readContents()`, and the main part always through `getMainDocumentPart()`, so the editor's
  `textPackageOver` passes unchanged once it declares the wider type.
- **D3 (a).** The walk reads a marshalled snapshot of each part's tree, linked to its objects by CR-006's binder, as
  docx4j's `InspectXml` reads a part. Normalising is off, and the marshal passes no report callbacks.
- **D4 (a).** Embedded faces are read by this package's own TrueType reader, docx4j's `InspectFace` ported, with the
  `.odttf` de-obfuscation and generated tables (Adobe's glyph list, its licence checked first; the first word of each
  letter's Unicode name). No font library is added.
- **D5 (a).** A metafile's text records are read by a reader of those records alone, the code pages through
  `TextDecoder`. Johab and any page that decodes otherwise than Windows does are settled in phase 3.
- **D6 (a).** `html reader absent`. A tag scanner finds a chunk's scripts, event handlers and references, and the chunk
  is `not_decoded`.
- **D7 (a).** The `Extractor`'s record now. The seven addresses in charts and embedded packages pend until CR-012's 5c
  and 5d. The portfolio drafts REQ-1204's sentence, scoped to the field, as D7's row gives it.
- **D8 (a).** REQ-903's counts are phase 4 of this CR, under `inspect: true`, off by default.
- **D9 (a).** Released once phases 1 to 3 are in.
- **D10 (b).** Jason, 2026-12-01: "(b) as recommended". A part a resolving load took elements out of is a skipped entry,
  and the inspection is `PARTIAL`. Findings in the selected branches are reported at the paths of the tree the package
  holds. Phase 2 has the resolving pass record on the part how many elements it took out, since its warnings say so only
  where the branches' text differs. Phase 2 also names the reason, which is this package's own rather than docx4j's, and
  tells the portfolio, for REQ-907's list. docx4j's record can follow if a caller needs a resolving load inspected. Named
  `mce.resolved` in phase 2 (section 5.3).
- **D11 (b).** Jason, 2026-12-01: "D11 to D13 as recommended". A metafile's code pages are generated tables of what the
  JDK 21 charsets docx4j decodes with give, for the five double-byte pages and the eleven single-byte ones. Each records
  Java's whole answer for a byte sequence, its malformed-input shapes included. `--check` holds them to the JDK, by
  hand. A double-byte table is imported only when a record needs it, and `TextDecoder` reads UTF-16 alone. This
  replaces D5's "through `TextDecoder`" for every other page. The mappings' source notice is checked before generating.
- **D12 (a).** The same day. The face tests read one table generated from Unicode 15.0's `UnicodeData.txt`, the case
  mapping's: docx4j's categories, the simple lowercase, and each letter's and digit's name's first word, held at
  generation to JDK 21. NFKC and NFKD come from the runtime. This replaces D4's runtime categories; the white-space and
  digit tests of phase 2 keep the runtime's.
- **D13 (a).** The same day. The metafile reader takes POI's framing and POI's reading of the text, font, select and
  delete records, from docx4j's copy, and skips every other record by its size. It is held to docx4j's answers on its
  80 metafiles, and a file POI refuses for a record skipped here is a listed difference.

## 7. Not in scope

- **`InspectionReport.markdown`** (docx4j CR-050 phase 5). The editor draws its own view, and the WD says a report is
  no conformance surface. A later section can add it if the editor or a tool wants it.
- **An HTML reader**, and so the `html reader present` rows. That is CR-012's phase 5e.
- **The companion `inspect` tool.** That is the editor's. docx4j-mcp's T9 left an excerpt's text out by default over
  MCP, since it lands in an agent's context. Here the finding always carries it, as docx4j's API does, and a tool
  decides its own default.
- **`hyperlink.script`**, until the three inspectors take it together (section 2.3).

## 8. Sources

- WD 0.105, section 9 (lines 2447 to 3023 as read 2026-11-30), sections 12.1 and 12.2, REQ-1204.
- docx4j `docx4j-core/src/main/java/org/docx4j/model/text/Inspect*.java` at `docx4j-17.3.7`.
- docx4j CR-050, sections 0 to 3 and phase 3's hand-offs (this package's acknowledgement of 2026-10-21 among them).
- `test/text-extraction/suite/phase0/expected-inspection.tsv` and `-status.tsv` (the 17.3.5 copy), and their diff to
  the 17.3.7 tag.
- The editor's request of 2026-11-30, and its `packages/editor-model/src/textmodel.mts` (`textPackageOver`).
