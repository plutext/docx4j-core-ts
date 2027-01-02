# CR-035: universal measures, table widths and a cell's start and end margins, read as Word reads them

**Status:** Implemented 2026-12-30, released in 0.10.0 (2027-01-02) (section 6.2). Proposed 2026-11-29 (Jason: "do it"); D2 to D5 decided
2026-12-30 as recommended (Jason: "yes, D2 to D5 as recommended"). Phase B's first item, the raise to the objects package's
0.10.0, came with CR-041 on 2026-12-23 (Jason: "Yes, port + raise"; section 6.1), and D1 with it.

**Counterparts:**
- docx4j's CR-089, the reference:
  - phase 4's class J, `8005a5dda`, a universal measure in the twips and half-point types;
  - phase 5, `5a2d20619`, the half-point sign, table widths, a cell's `w:start` and `w:end`, a negative font size and an
    absent page margin.

  Both are on `VERSION_17_3_8`, unpushed when this was written. docx4j's `LenientInteger` is CR-017's oracle (docx4j
  CR-065, CR-066).
- The objects package's CR-025, `docs/change-requests/CR-025-universal-measures-and-cell-margins.md`, for the reading:
  proposed 2026-11-29 at this CR's request, uncommitted, nothing built (section 3.1).
- docx4j-python's CR-043 Phase C, its port of class J. The Word rounds are shared under its Q6.
- The portfolio's `word_defects.md`: WD-005 (a twips measure's minus sign dropped) and WD-006 (a negative font size drawn
  at 1638 pt).

## 0. Summary

ECMA-376 allows a universal measure from its 2nd edition: a decimal and a unit, such as `10mm`, `0.5in` or `36pt`. It is
allowed in the twips and half-point measures, and, with a percentage (`50%`), in a table width (`CT_TblWidth/@w:w`).
Word 365 opens all of these silently and reads each one (section 2). Ten of docx4j's 10,000 catalogue documents give
their page margins as `10mm`.

Here each such value is dropped at load as `value.refused`, so the readers read the inherited value. An edited save then
writes the element without the attribute, with nothing reported, losing what Word reads. A cell's `w:start` or `w:end`
margin, which the objects package's `w:tcMar` has no place for, is skipped at load and classed lost, so an edited save of
such a document is refused (section 1).

Proposed:
- **The reading:** the objects package's (section 3.1).
- **This package:**
  - the raise to that release;
  - the `PropertyResolver` merges docx4j's `StyleUtil` changed in `5a2d20619`: a negative font size merged as absent,
    and `w:start` over `w:left`, `w:end` over `w:right`;
  - an absent page margin read as 1440 twips where this package takes the text width (section 3.2).

## 1. What happens today

Measured 2026-11-29 on core-ts `924fa0b` over objects 0.9.1, on packages built in memory from `createPackage` (the scratch
scripts in section 7; no Word involved):

- **Every universal measure is `value.refused`, the attribute dropped:**
  - `w:pgMar` `10mm`, `0.5in`, `3pi`, `36pt`, `3pc`;
  - `w:pgSz` `210mm` and `148mm`;
  - `w:ind` `-0.5cm` and `2cm`;
  - `w:spacing` `w:after="36pt"` and `w:line="12pt"`;
  - `w:sz` `24pt`;
  - `w:position` `-3pt`;
  - `w:tblW` `5cm` and `50%`.

  The objects package's `wordInteger` reads Word's numeric form only (`WORD_NUMBER`). Its comment says Word refuses a
  document for letters, which section 2 shows is false for these types.
- **The readers read the inherited value.** `Paragraph.leftIndent` is 0, `spaceAfter` 10 (the document default) and
  `font.size` 11.
- **An edited save loses the values silently.** It writes `<w:pgMar w:gutter="0"/>`, `<w:pgSz/>`, `<w:ind/>`,
  `<w:spacing/>` and `<w:sz/>`, and every list on `pkg.lastSave` is empty.
  - `value.refused` is outside CR-025's loss gate, since CR-017 P1 took such a form to be one Word refuses the document for.
  - Word reads an absent page margin as 1440 twips (round cr089-p5, section 2), so the saved file opens with inch margins
    where the source had 1 cm.
- **A cell's `w:start` or `w:end` margin** (`w:tcMar`) is `part.skipped`, `onSave: lost`, so an edited save throws
  `SaveLossException`. A table's (`w:tblCellMar`) reads, and nothing merges it: `isEmptyTblCellMar` and
  `mergeTblCellMar` (`src/model/properties/catalogue.mts:272`, `:637`) read top, left, bottom and right, as docx4j's did
  before 17.3.8.
- **A negative font size** (`w:sz w:val="-24"`) loads and is merged as any other value (`mergeHps`, `catalogue.mts:340`).
- **An absent page margin** is 0 in the three readers that take a section's text width:
  - `InlinePicture.mts:285`, a mapped picture's fit;
  - `Body.mts:1075`;
  - `tableColumns.mts:51`, a table's columns.

**Reach in this repository.** A scan of the 1,462 `.docx`, `.docm`, `.dotx` and `.xml` files under `test/` (section 7)
found:
- no universal measure, no percentage width and no `w:start` or `w:end` margin;
- a negative `w:sz` in two of CR-017's probes only: `integer-attributes/cr066/groups/cr066-N.docx` and
  `.../round6/groups/cr066-r6-R.docx`.

So no parity golden should move when the goldens are recut from a docx4j release holding these rules (CR-001 section 27).

## 2. What Word does

Word 16.0.20326.20318. Each round was read by the portfolio, or by docx4j, and every job opened silently unless stated.

| Round | What it settles |
|---|---|
| cr089-j1 (docx4j, 13 cases) | `10mm`, `1cm` are 567 twips; `0.5in`, `36pt`, `3pc`, `3pi`, `12.7mm` are 720; `210mm` x `148mm` 11907 x 8391 (56.7 twips a millimetre, truncated); `24pt` on `w:sz` 48; `-0.5cm` on `w:ind w:left` +283 (WD-005) |
| cr043-c and c2 (python CR-043 Q6, 14 probes) | `.5in`, `10.mm`, `+1cm` read; `10MM` and `1e1mm` **refused** ("Word experienced an error trying to open the file"); `11.3pt` on `w:sz` 22; `w:spacing w:line="12pt"` 240 under `auto` and `exact`; the sign dropped on `w:ind` left, right, firstLine and hanging; **kept** on `w:position` (`-3pt` is -6, the text lowered); kept on `w:sz` (`-12pt` is -24, which Word holds in 16 unsigned bits, 65512, and draws at 1638.48 pt: WD-006) |
| cr043-d1 (python, 30 jobs) | every `CT_TblWidth` holder tried takes a unit (`w:tblW`, `w:tcW`, `w:tblInd`, `w:tblCellMar`, `w:tcMar`, `w:tblCellSpacing`, `w:wBefore`): twips, truncated, **the sign kept** (`w:tblInd` `-1cm` -567, the table 1 cm into the margin); the type becomes `dxa` under `pct`, `auto` or none; `50%` under `pct` 2500; no refusals |
| cr089-w1 (docx4j, 16 probes, each twice) | a percentage is read under any type (`dxa`, `auto`, `nil`, none) and saved `pct`; whole percents times 50 (`33.3%` and `33.339%` 1650, `100.0%` 5000, `+50%` 2500, `.5%` 0, `5.%` 250, `-50%` -2500); a percentage on `w:tblInd` ignored; `w:tblCellMar/w:start` `14pt` saved as `w:left` 280 |
| cr089-w2 (docx4j, 11 probes, each twice) | `w:start` wins over `w:left` and `w:end` over `w:right`, in either order, in `w:tblCellMar` and `w:tcMar`; saved as `w:left` and `w:right`; under `w:bidiVisual` `w:start` is still the visual left |
| cr089-p5 (docx4j, 10 of 10 silent) | a page margin (`w:top`, `w:bottom`, `w:left`, `w:right`) absent from `w:pgMar`, or no `w:pgMar` at all, is 1440 twips, and Word's save writes 1440 |

Not measured:
- a negative value on the signed half-point attributes other than `w:position`;
- a negative measure on `w:tcW`, the cell margins, `w:tblCellSpacing` and `w:wBefore`;
- `w:wAfter`, and `w:tblpPr`'s positions;
- exponents with units other than mm;
- a right-to-left paragraph in a `w:bidiVisual` table's margins;
- what Office JS reports for a negative font size.

## 3. Proposal

### 3.1 The reading (the objects package)

docx4j's rules, as its `LenientInteger` now holds them:
- **The twips and half-point types** (`ST_TwipsMeasure`, `ST_SignedTwipsMeasure`, `ST_HpsMeasure`,
  `ST_SignedHpsMeasure`) read a universal measure:
  - the form is `[+-]?(digits[.digits?] | .digits)(mm|cm|in|pt|pc|pi)`;
  - twips per unit: mm 56.7, cm 567, in 1440, pt 20, pc and pi 240, the product truncated;
  - a half-point measure is a tenth of the twips value, truncated;
  - the minus sign is dropped in the twips types (WD-005) and kept in the half-point ones.
- **`CT_TblWidth/@w:w`** reads:
  - a unit as twips with its sign, the type set to `dxa`;
  - `N%` as Word reads an integer, truncated to whole percents, times 50, the type set to `pct`.

  Whatever `w:type` said, the type is set once both attributes are read.
- **`CT_TcMar`** gains `w:start` and `w:end`.

What that CR decides is its own. Its recommendations, as its session gave them on 2026-11-29, were decided as recommended
on 2026-12-23 (its `78dc521`, at Jason's word, as its session reported the same day), and
built the same day (its `da09f52`, `modules/` regenerated from docx4j `c8c09a13d`, and `2deff20`, the facade, tests and
docs; pushed the same day, origin/main at `2deff20`, at Jason's "push then do the port"; its release 0.10.0 waits on this
package's go). Its D6
(the smoke test reads the rounds' cases as data, and Word's saves follow as fixtures with their owners' leave) touches only
that package:
- **D1, the attributes:** a table, `WORD_MEASURES` in `helpers/wml`, by `TYPE_NAME` and property. It holds the 47
  attributes in 20 classes that docx4j's `wml.xsd` types as a twips, signed twips, signed half-point or
  measurement-or-percent type, and `CT_HpsMeasure/@w:val`, each marked `twips`, `halfPoints` or `width`.
- **D2, the type rewrite:** the facade's composed unmarshal sets `TblWidth.type`, so a caller passing `onWordReading`, as
  `XmlPart` does (`src/parts/XmlPart.mts:500`), gets it. A caller replacing `onInvalidValue` doesn't.
- **D3, the kinds:** `WordReading.kind` gains `'value.universal'` and `'value.percentage'`, and the refused forms stay
  `'value.refused'`. A union widened is a type change, so the release would be a minor, 0.10.0. This package's `^0.9.1`
  doesn't reach it; the raise is phase B's.
- **D4, the range report:** as for the same integer written plainly. `-12pt` on `w:sz` holds -24 and is reported with
  `wordReads` 65512, as `-24` is on 0.9.1.
- **D5, the regeneration:** from docx4j `3bd768f02`, in that CR. Its dry run changed four generated files:
  - `TcMar` gains `start` and `end`;
  - `RPr` and `ParaRPr` gain `alternateContent`, docx4j CR-091's element, which 0.9.1 drops and the regeneration keeps;
  - the tracked originals' `egrPrBase` admits it;
  - `TblWidth.w` stays a number.

  The second bears on this package's CR-034 (its D5).

On this side:
- each new kind reaches `ValueKeptWarning` on the part and `pkg.warnings`, with a message in CR-017 P1's form ("read as
  567, as Word 365 reads it"). `ValueKeptWarning.code` is a closed union of today's four kinds
  (`src/opc/mce/preprocessor.mts`), and `XmlPart`'s `valueKept` assigns `WordReading.kind` to it, so the union widens with
  the raise, in the same commit, or the raise fails the typecheck (the objects session, 2026-12-23);
- the `value.refused` message, "dropped: Word 365 refuses a document with this value", stays for the forms Word was
  measured to refuse;
- the regeneration's other changes, as its session listed them on 2026-12-23, reach the raise too:
  - `el.ins` and `el.del` no longer set `TYPE_NAME`. Nothing here calls them: this package writes a `w:ins` or `w:del`
    with its `TYPE_NAME` itself (`src/model/content/tracking.mts`'s `ins` and `del`);
  - `CTRPrChange.rPr` stays required in the type but is undefined in Word's nested form (a structure's `m:ctrlPr`
    `w:ins`). Every read here goes through `change.rPr?.` (`TrackedChange.mts`, `tracking.mts`), so none throws; what such
    a change means is the port of docx4j `28b5a4e91` and `c8c09a13d`'s revision and text rules, which this package takes
    with the raise and which waits on Jason's order, as a math run's `w:ins` holding a `w:del` does;
  - `RPr` and `ParaRPr` gain `alternateContent` typed and unresolved. CR-034's pass replaces every such element on the
    DOM before the unmarshal, on both load routes and `insertOoxml`'s fragment route, so only a tree built by hand holds one;
  - the objects package's `test/fixtures/cr025-probe/` holds all eight rounds' parts (cr089-j1, -w1, -w2; cr043-c, -c2,
    -d1; mathrev-w1, -w2) beside Word's saves, which this CR's own round tests can read.

### 3.2 This package

- **The raise** to the objects release (CLAUDE.md's floor sentence).
- **A negative font size merged as absent** (D2): `mergeHps` returns the destination where the source's `val` is negative,
  as docx4j's `StyleUtil.apply(HpsMeasure, HpsMeasure)` does since `5a2d20619`. This covers `w:sz`, `w:szCs` and
  `w:kern`, all through `mergeHps`. The tree keeps the value as written. CR-017's `value.out_of_range` still reports it
  (`wordReads` 65512).
- **Start over left, end over right** (D3), in `isEmptyTblCellMar`, `mergeTblCellMar`, `isEmptyTcMar` and `mergeTcMar`:
  - each level's `w:start`, where it has a `w:w`, is that level's left, else its `w:left`; `w:end` likewise for the right;
  - the merged result is held as `w:left` and `w:right`, with no `w:start` or `w:end`, as Word saves it and as docx4j's
    merge holds it;
  - `isEmpty` counts `w:start` and `w:end`.

  This is docx4j's `org.docx4j.model.table.CellMargins`, a small helper in `src/model/properties/` (`cellMarginLeft`,
  `cellMarginRight`).
- **An absent page margin is 1440** (D4) in the three text-width readers: `InlinePicture.mts:285`, `Body.mts:1075`,
  `tableColumns.mts:51`. This is docx4j's `PageDimensions.ABSENT_MARGIN_TWIPS`. The tree isn't changed.

### 3.3 Unchanged

- A value Word refuses a document for (`10MM`, `1e1mm`, CR-065's forms) is still `value.refused`.
- `Table`'s and `TableCell`'s `width` read and write `w:tcW` as today: a width read from `5cm` is `dxa` 2835, 141.75 pt.
- The measurement setters (`wordRange.mts`) write integers, as now.
- An untouched part is still copied byte for byte.

## 4. Decisions

D2 to D5 were decided on 2026-12-30, each as recommended (Jason: "yes, D2 to D5 as recommended"). D1 (a) came with the raise
(section 6.1), the reading being the objects package's.

- **D1. Follow docx4j's sign rule** (twips drop, half-points keep), though WD-005 makes the twips rule a Word defect.
  (a) as docx4j and Word; (b) the standard's reading (the sign applied). **Recommended (a).** This package reads as Word
  365 reads, and docx4j is its oracle (Jason in docx4j's session: "follow Word's dropped sign"; in docx4j-python's: "keep
  the minus sign on half-point measurements as Word does"). The reading is the objects package's, so D1 is that CR's to
  record, and this one follows it.
- **D2. A negative font size.** (a) merged as absent, the inherited size standing, as docx4j does (Jason: "Use the run's
  inherited size instead, record Word's behaviour as a defect"); (b) held and merged as written, as today. **Recommended
  (a).** `Font.size` goes through the resolver, so it reads the inherited size too. Office JS's reading of such a run is
  unmeasured; if a Word round shows it differs, the content API's read would follow Office JS (CR-012 D2's rule) and the
  resolver would stay docx4j's.
- **D3. Cell margins.** (a) start over left and end over right at each level, held as left and right, as docx4j and
  Word; (b) left and right only, as today. **Recommended (a).** The table's half can be built before the objects release
  (phase A); the cell's needs it (phase B).
- **D4. An absent page margin.** (a) 1440 in the text-width readers, as Word reads it (cr089-p5); (b) 0, as today.
  **Recommended (a).**
- **D5. A `value.refused` that Word wasn't measured to refuse.** After section 3.1 the refused forms in the twips and
  half-point types are measured ones. But round cr043-d1 found no form Word refuses in `CT_TblWidth`, and forms such as
  `10px` there are unmeasured. An edited save drops such a value silently. (a) leave it as CR-017 P1 has it; (b) class
  it `lost` in CR-025's gate, so an edited save is refused unless `checkLossOnSave` is off, as CR-025 D15 classes a shape
  nobody measured. **Recommended (b)**, held to a list of the forms and types Word was measured to refuse, which the
  objects CR's table can carry. Its cost is a refusal where the value may be one Word refuses anyway.

## 5. Tests

- **`test/universal-measures/`**: the rounds' files (sources, Word's saves and PDFs where the bridge share holds them),
  copied unedited with a SHA-1 manifest, outside `fixtures/`, as CR-029's and CR-030's are. The portfolio's rounds are in
  the bridge's `portfolio/cr043-*/` and `portfolio/cr043-c2-*/`. Where docx4j's own rounds (cr089-j1, w1, w2, p5) are
  kept is to be found.
- **`universal-measures.test.mjs`:**
  - each source read by both load routes, every value held to Word's save of it (the integer, and `w:type` for a width);
  - the warning per value;
  - an edited save writing Word's integers, nothing lost;
  - `10MM` and `1e1mm` still `value.refused`;
  - Word's saves reading the same values with no warning.
- **docx4j's tests mirrored:**
  - `LenientIntegerTest`'s four new tests through the objects facade (unless the objects CR carries them);
  - `CellMarginsTest`'s three, on the `PropertyResolver`'s `getEffectiveTblPr` and `TcPr`;
  - `TableWidthUnitTest`'s 30 probes as a table of inputs and Word's saved values (its PDF half is docx4j's alone);
  - `CellMarginStartEndTest`'s margins, as resolved values.
- **The two `cr066` probes** with a negative `w:sz`: the resolver's size now the inherited one, their `value.out_of_range`
  warnings unchanged.
- **The full suite and the parity goldens** at zero differences (section 1's scan).

## 6. Phases

- **Phase A** (this package alone):
  - D2's merge;
  - D3's table half;
  - D4's page margin;
  - their tests on files built in memory.

  It needs no objects release, since a negative integer and `w:tblCellMar/w:start` already load.
- **Phase B** (after the objects package's CR-025 is released):
  - the raise to 0.10.0. A run's `w:rPr` holding an `mc:AlternateContent` then loads it typed, not skipped. Until CR-034's
    pass is built, the readers read no branch of it, and an edited save writes it back whole rather than being refused.
    The tests that hold today's skip move with the raise;
  - D3's cell half;
  - D5 if decided (b);
  - `universal-measures.test.mjs` over the rounds' files.

### 6.1 The raise, built with CR-041 (2026-12-23)

Built and tested against the objects package's pushed `2deff20`, linked with `npm install --no-save`. The objects package
released 0.10.0 the same day (tag `7669df4`, `2deff20` and the version, shasum `362db678...`); `package.json` and the lockfile
are at `^0.10.0`, in the commit with CR-041. Its `dist/` and `modules/` are byte for byte the checkout's tested here.
- `ValueKeptWarning.code` takes `value.universal` and `value.percentage`. Their message says the form, "is a universal
  measure" or "is a percentage", where the other kinds' says "is not a value its type allows", then "read as 567, as Word
  365 reads it" (`XmlPart`'s `valueKept`).
- The property catalogue's `RUN_EXCLUDED` gains `alternateContent`, the member `RPr` and `ParaRPr` gain: CR-034's pass
  replaces the element on every read, and docx4j's `PropertyCatalogueTest` leaves it out the same way.
- `mc-rpr.test.mjs` drops reparts-w1's T6 from its pin: the objects package's CR-026 merges a mark's repeated `w:rFonts` as
  Word does.
- Nothing else moved: the full suite 2,409 of 2,411 before those two and 2,411 of 2,411 after (with CR-041), the typecheck
  clean; on npm's 0.10.0, the typecheck clean and the full suite 2,412 of 2,412 (one more test since, CR-036's). Every part a load re-marshals, 9,200 in 555 fixtures here and docx4j's `charts/` resources, hashes the same under
  0.9.1 and `2deff20`, and the same 19 files are refused: none holds a universal measure, a mark's repeated `w:rFonts` or a
  nested math revision, and CR-034's pass takes an `mc:AlternateContent` out of run properties before the unmarshal.

Not built then: D2's merge, D3's table and cell halves, D4's page margin, D5, and `universal-measures.test.mjs` (section 6.2). A
universal measure reads as Word's integer through the objects package, with nothing here to decide.

### 6.2 The rest, built 2026-12-30

- **D2.** `mergeHps` (`catalogue.mts`) leaves the size beneath a negative one, for `w:sz`, `w:szCs` and `w:kern`. The tree and
  the direct view keep the value, and it is still reported (`value.out_of_range`). A negative size in `w:docDefaults` itself is
  read as written, as docx4j's resolver reads it.
- **D3.** `src/model/cellMargins.mts` is docx4j's `CellMargins`: `w:start` where it has a value, else `w:left`, and `w:end`,
  else `w:right`. The table's and the cell's merges read both sides through it and hold the result as `left` and `right`, and a
  `w:start` or `w:end` alone no longer counts as empty. Two other readers use it, the box a mapped picture is fitted to
  (`pictures.mts`, which took a table's `w:left` first and a cell's `w:start` never) and `joinTables` (`tableJoin.mts`, which
  read `w:left` and `w:right` only, as docx4j's own does: a departure, so that the joined rows keep the margins they were drawn
  with).
- **D4.** `src/model/pageMargins.mts`: a side margin the section doesn't state, or all of them where there is no `w:pgMar`, is
  1440 in the three text-width readers. The gutter stays 0 and the document unchanged.
- **D5.** `src/opc/refusedValues.mts` is the list: the objects package's twips and half-point attributes, on the elements the
  model has them on, and the seven forms Word was measured to refuse, each with its file. Word was measured on
  `w:spacing/@w:before`, `w:pgMar` and `w:ind`; the list takes that for the two types, as D5 has it. A `value.refused` on it is dropped as
  before and names the file in `measured`. Any other has `onSave: 'lost'` and its own message: one in a table width, where no
  round found a form Word refuses; in a count or a number (`w:numId="abc"`), where nobody has measured one; or in a form nobody
  ran (`10px`). A changed part holding one isn't saved (`SaveLossException`, a `values` loss with the count), unless
  `checkLossOnSave` is off, when each is on `pkg.lastSave.lostValues`. A part read and not changed is copied, as ever. As with
  skipped content, the gate can't tell that a caller has since set the attribute: `setContents` clears it.

**Checked.**
- `test/universal-measures.test.mjs`, eleven tests, eight of which fail on the code before this. The rounds' files are the objects
  package's (`test/fixtures/cr025-probe/`), one run of each probe: each of the 58 in the five measure rounds read by both load
  routes, edited and saved, with Word's integers and widths but for the three differences the objects package states, and
  cr089-w2's eleven margins resolved to those of Word's saves.
- Before and after over 5,175 documents (this repository's, docx4j's and the comparison corpus): the paragraphs' fonts and formatting, the
  tables' effective styles, the width of an inserted table, and an edited save. One thing moved, D4's width, in 15 copies of
  five `part-not-read/` documents that have no `w:pgMar`. No save is newly refused.
- Over 3,785 of them, only the CR-065 probes hold a `value.refused` at all, every one on the measured list.
- The full suite 2,630 of 2,630, the parity goldens among it at zero differences, and the typecheck clean.

## 7. Scratch (2026-11-29)

In `/tmp/claude-1001/-home-jharrop-git-docx4j-core-ts/9c73c0f3-a981-4f83-887b-47d281b9d9cb/scratchpad/univ/`:
- `probe.mjs`: margins, sizes, indents, spacing, the edited save;
- `probe2.mjs`: line, position, `tblW` `5cm`, `10MM`;
- `probe3.mjs`: `50%`, `w:tblCellMar/w:start`, `w:tcMar/w:start` and the refused save;
- `scan.mjs`: section 1's reach.

## 8. Not in scope

- docx4j's layout of a percentage `w:tblInd` (ignored) and of a negative or zero table width (fitted to content). This
  package lays nothing out.
- docx4j's other CR-089 classes (PDF output, the preprocess guard, `RelationshipsPart.getPart` on a relationship with no
  target), each to be read for a counterpart on its own.
- docx4j-python's percentage reading, which its CR-043 Q8 settles.

## 9. Sources

- docx4j `8005a5dda` and `5a2d20619`:
  - `LenientInteger.java`;
  - `wml.xsd`, `bindings.xjb` and `ModifyGeneratedSources.java`;
  - `StyleUtil.java`, `CellMargins.java` and `PageDimensions.java`;
  - CR-089 section 8, U8 to U10;
  - the tests named in section 5.
- The portfolio's readings, in its session's scratchpad:
  - `/tmp/claude-1001/-home-jharrop-git-docx4j-portfolio/3a5d3b35-1f2c-42ce-b08c-61019b262b73/scratchpad/cr043-c/word.md`;
  - the same scratchpad's `cr043-d1/`, `cr089-w1/` and `cr089-w2/`.
- CR-017 (P1, the readings), CR-025 (the loss gate, D15), CR-001 section 27 (the goldens' release).
