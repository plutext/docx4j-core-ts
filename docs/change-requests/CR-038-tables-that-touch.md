# CR-038: tables that touch, as Word reads them (docx4j CR-098)

**Status:** Proposed 2026-12-13. Jason answered "yes to all 4" to a list whose third item was "Paste fix: should I put an
empty paragraph between adjacent tables in HTML paste and the XHTML binding, and open a CR for the Office JS part?".
- **Section 3 is implemented** (13 December 2026): the HTML module's writer, which serves the XHTML binding pass, puts an empty
  `<w:p/>` between two tables in a row. 2,180 of 2,180 tests pass on Node 24, and typecheck is clean.
- **Phase 0 is done** (sections 4 and 4.1): the Office JS round `core-ts-touching-tables` ran on 14 December 2026, 44
  jobs, all silent (Jason: "Yes, write and run it (Recommended)", 13 December 2026). Office JS's `body.tables` lists
  Word's tables, joined by R3, on all 36 of docx4j's probes. Word's `insertTable` always leaves a paragraph between
  tables. Its `insertHtml` separates two pasted tables with a hidden-mark paragraph. Deleting the paragraph between two
  tables joins them.
- **D1 to D5 are decided as recommended** (Jason: "decisions as recommended", 15 December 2026): D1 (b), D2 (a),
  D3 (a), D4 (a) and D5 (a) (section 5).
- **Phase 1 is designed** (section 7, 21 December 2026; Jason: "CR-038 design phase 1"): a `Table` over several `w:tbl`
  elements, read and written by R3, and `Body.insertTable` as Word writes it. Nothing is built.
- **Phase 0b is done** (sections 7.8 and 7.10, 21 December 2026; Jason: "order the measurements those decisions
  contemplate", which decided D11 (a)): the Office JS round `core-ts-touching-tables-0b`, 27 jobs, all silent. Word
  formats a joined table as one table, each part's rows under their own look; it lists a table in a control as the
  body's; it writes columns across one grid and refuses two; its `insertTable` adds a paragraph only before a table.
  D6 to D10 are decided as recommended (Jason: "CR-038 decisions as recommended", 22 December 2026).
- **The editor is the main use** (section 7.11, 22 December 2026; Jason: "the main use case for this is the editor, which
  should join tables per the rules when the content between them is deleted; conversely, the editor could have a UI to
  split a table into two"). Phase 0's saves give Word's form for a join. Word's split is unmeasured, here and in docx4j,
  since Office JS has none. D14 is decided (a) (Jason: "order the VBA job", 22 December 2026). The round
  `core-ts-table-split`, a trusted script driving Word's object model, ran the same day, all silent (section 7.11). Word
  puts a plain `<w:p/>` between the halves; the second takes the first's `w:tblPr` with its rows' `w:tblPrEx`; each half
  gets its own grid; and under tracking only the paragraph's mark is inserted, so Reject All joins the tables again. D12,
  D13 and D15 are decided as recommended (Jason: "CR-038 decisions as recommended", 22 December 2026): the rule exported,
  a join helper writing Word's save form, and D15's short Office JS round first (section 7.12, run the same day: where R3
  keeps two tables apart, Word deletes the paragraph between and leaves them touching).
- **Phase 1 and the editor's helpers are implemented** (section 7.13, 22 December 2026; Jason: "build CR-038's phase 1 and
  the editor's helpers"): `touchingTables.mts` (R3, docx4j `3d34a104c`'s drop rule), a `Table` over its run of `w:tbl`
  elements, the joined `TableContext` (D7), `Body.tables` into controls (D6), `insertTable` as Word's (D2), D9's column
  writes, `nestingLevel` and the paragraphs either side (D10), and `tableJoin.mts`: `joinTables`, `splitTable`,
  `splitTableAt` and `deleteParagraphBetweenTables`, exported from `./model` (D12 to D15). Every job of the four rounds runs
  through the shim held to Word's report, and the helpers to Word's saves; what differs is pinned.
- **D16 (b) and section 7.14 are implemented** (22 December 2026; Jason: "D16: add the outline field that names the joined
  table"; "Section 7.10's three findings: fix 1 and 3, run the round for 2"). `outline()` names a joined table by its first
  part's address. `Table.style` reads the default table style's name. `insertTable` writes Office JS's Table Grid and
  `w:tblLook`. `headerRowCount` and `isHeader` follow Word's rule, measured by the round `core-ts-header-rows`.
- **Done**, and released in 0.10.0 (2027-01-02). Committed `79bb65c` and pushed (Jason: "Commit and push CR-038", 22 December 2026). Section 7.7's items are not
  scheduled.

**Counterparts:**
- docx4j CR-098 (DONE 2026-12-10): rule R3, its §2.2 to §2.4 measurements and its §4.3 hand-off.
- docx4j-markdown's importer fix, docx4j `68e8cd41b` on `VERSION_17_3_9` (Jason: "insert an empty w:p between them",
  10 December 2026), whose form section 3 takes.
- docx4j-python's own CR, which waits on this CR's phase 0 for the table count and for Word's `insertTable` at the end
  beside a table (docx4j CR-098 §4.3).

## 0. Summary

Two tables with nothing but bookmarks between them (`</w:tbl><w:tbl>`, in a body, a cell, a header or a note) are a
pair of touching tables. docx4j CR-098 measured that Word reads such a pair as **one** table unless rule R3 keeps them
apart, and Word's re-save writes them as one `w:tbl`.

This package doesn't render, so there is nothing to draw. It meets the rule in two places:
- **Its writers.** The HTML module wrote two adjacent tables touching, with the same `w:tblPr` but for the style, so
  Word opened them as one. Section 3 fixes this, taking docx4j-markdown's form. The content API can also make a
  touching pair: `Body.insertTable` twice at the End (measured here: `tbl tbl`) or at the Start, `insertOoxml` and
  `insertXml` beside a table, and deleting the only paragraph between two tables. What Word's own Office JS does in
  those cases is unmeasured. Phase 0 measures it.
- **Its readers.** `Body.tables`, `Range.tables`, a control's tables and a cell's count `w:tbl` elements. After
  opening, Word's model has one table where the file has two. Whether Office JS's `body.tables` reports one or two is
  unmeasured. Phase 0 measures it.

The text model stays docx4j's. docx4j CR-098 applies the rule only in its PDF and HTML output, not in its model, text or
Markdown.

## 1. Word's rule (docx4j CR-098 §2)

**Rule R3.** Touching tables are one table unless one of these holds:
- a table-wide property differs:
  - `tblStyle`;
  - `tblpPr` (one floats, or the two float at different positions);
  - `bidiVisual`;
  - the effective `tblLayout`, which is the old value from a `w:tblPrChange` when the current `tblPr` has none;
- each table carries its own `w:tblPrChange`.

R3 agrees with all 122 pairs in docx4j's census, all 30 gold-w19 probes and gold-w19b's six untracked probes. Word
applies it row by row (§2.3).

**What keeps tables apart:**
- a paragraph between them, even an empty one, and even one whose mark is tracked as deleted (with marks shown);
- a content control around either table.

**What doesn't:** differences in `tblW`, `jc`, `tblInd`, `tblBorders`, `tblCellMar`, `tblCellSpacing`, `shd`,
`tblLook`, `tblCaption`, `tblOverlap`, `tblStyleRowBandSize`, `tblDescription` or the header row.

**Where the measurements are:** Word 16.0.20326.20440's re-saves and PDFs, rounds gold-w19 and gold-w19b, 9 December 2026,
on the bridge share at `bridge/portfolio/gold-w19*`. docx4j-76 gave leave on 10 December 2026 to copy their inputs and
Word's results whenever a round or fixtures need them. They are constructed probes with no corpus content.

## 2. Where this package meets it

**Writers:**
- **The HTML module** (`blocksToXml`, `src/html/elements.mts`): two table blocks in a row were written touching, and
  every table it writes has `<w:tblW w:w="0" w:type="auto"/>` and no layout, so only a different style could keep
  them apart. The same writer serves the XHTML binding pass (CR-005 section 8.2) and a table nested in a cell. Fixed
  in section 3.
- **`Body.insertTable`:** at the End after a table, or at the Start before one. It writes the table with nothing
  between, measured on a new package (`createPackage()`'s body holds no paragraph): twice at the End gives
  `tbl tbl`, then twice at the Start gives `tbl tbl tbl tbl`. Word's own `insertTable` is unmeasured.
- **`insertOoxml` and `insertXml`:** a fragment holding a table, put beside a table, or a fragment holding a touching
  pair. Both are written as given.
- **Deleting the only paragraph between two tables:** `Paragraph.delete`, and a `Range` deletion that takes the
  paragraph.

The editor's paste builds its own nodes from the HTML module's blocks (`packages/editor/src/view/paste.ts`), not
through `blocksToXml`, so section 3 doesn't reach it. The editor has been told.

**Readers:** `Body.tables`, `Range.tables`, `ContentControl.tables` and `TableCell.tables` all count `w:tbl` elements.

## 3. The paste and XHTML writers (implemented 2026-12-13)

`blocksToXml` writes an empty `<w:p/>`, with no properties, before a table block whose previous block is a table. This
holds at every level: the fragment itself, and the blocks in a cell, which `tableXml` writes through `blocksToXml`. It is
docx4j-markdown's form. Nothing is added where a paragraph stands between, and nothing before a first table. A cell
whose last block is a table still ends with a paragraph (CR-002 section 55).

**The XHTML binding pass** writes the markup into its control. So a table first in the markup, after a table before
the control, is kept apart by the control (R3's "a content control around either table"), and nothing is written
outside the control. This is where it departs from docx4j-markdown's `importToMainDocumentPart`, which writes a
paragraph where the body already ends in a table: here nothing is appended to a body.

**Tests:**
- `html.test.mjs`:
  - two tables in a row get the paragraph, and reload as two;
  - none is added where a paragraph stands between, nor before a first table;
  - in a cell too, with the cell's final paragraph kept.
- `html-binding.test.mjs`:
  - a bound control's markup of two tables is written `tbl p tbl` and reloads so;
  - a control after a table, bound to markup starting with one, writes nothing outside itself.

These mirror docx4j `68e8cd41b`'s `tablesInARowKeptApart`, `noParagraphAddedWhereOneStandsBetween` and, as the
departure above, `tableImportedAfterABodyEndingInATable`. Every capture under `test/fixtures/html/` builds as before,
since none holds two tables in a row.

## 4. Phase 0: an Office JS round

A Word 365 round through the portfolio's bridge, using the `check` verb as `core-ts-table-shading` did: a script per
job, then Word's save of the copy. Its inputs are docx4j's gold-w19 and gold-w19b inputs, copied as docx4j-76 allowed,
plus a template built here.

**Reads**, on each gold-w19 input and gold-w19b's six untracked ones:
- `body.tables`: the count, and each table's `rowCount` and `values`;
- `body.paragraphs`: the count;
- `table.nestingLevel`, on `cell`;
- `table.getNext()` / `body.tables.getFirst().getNext()`, where Office JS has them.

This answers whether Office JS reports Word's joined table or the file's two. If it reports one, the
`R3 kept apart` cases (`style`, `layout`, `bidi`, `float`, `sdt`, `delmark`) show it reporting two where R3 says so.

**Writes**, each on a fresh copy of a template holding one table and nothing after it, each followed by Word's save:
- `body.insertTable(2, 2, 'End')` with the body ending in a table, and `'Start'` with it starting with one;
- `table.insertTable(2, 2, 'After')` and `'Before'`;
- `body.insertHtml` of `<table>…</table><table>…</table>`, at the End;
- `body.insertOoxml` of a package holding two touching tables of one style;
- `paragraph.delete()` on the only, empty, paragraph between two tables of one style.

Each save shows whether Word writes a paragraph between, joins the tables, or refuses.

**As built** (14 December 2026; Jason, 13 December 2026: "Yes, write and run it (Recommended)", to "Run CR-038's phase 0,
the Office JS round on touching tables? ..."). `test/touching-tables/build.mjs` writes the template and the staging set
`core-ts-touching-tables`, 44 `check` jobs, each with `formats: ["docx"]`. Two builds are byte-identical.
- **36 reads** (`tt-r-<variant>`): one on each of gold-w19's 30 inputs and gold-w19b's 6 untracked ones. They are
  copied unedited into `test/touching-tables/gold-w19/` with a SHA-1 manifest, under docx4j-76's leave.
- **8 writes** (`tt-w01` to `tt-w08`) on `tt-template.docx`: createPackage()'s parts, the body holding table A (two
  rows by two columns, as gold-w19's base: 9026 twips fixed, single borders, no style, `tblLook` 04A0), an empty
  paragraph, table B, and the final paragraph. The writes are:
  - `body.insertTable` at the Start and at the End;
  - A's `insertTable` After;
  - B's `insertTable` Before and After;
  - `A.getParagraphAfter().delete()`;
  - `body.insertHtml` of two `<table>`s;
  - `body.insertOoxml` of two touching tables, at the End.
- **What each script reports:** `body.tables` (each table's `rowCount`, `nestingLevel` and `values`, every property in
  a sync of its own); the paragraphs with their `tableNestingLevel`; the body's blocks from `getOoxml()`. For a write,
  it reports these before and after the write, and the write's outcome.

**Run through the Word shim here first,** each job's own script on its own input. Every script ran and reported, and
`Table.insertTable`, `getParagraphAfter` and `insertHtml` were refused as unsupported, as the scripts allow. What the
shim answered:
- `body.insertTable` at the Start writes `T T p T p`, touching A.
- At the End it writes after the final paragraph, so the body ends in a table: `T p T p T`.
- `insertOoxml` at the End puts its two tables after B, touching it and each other: `T p T T T p`.
- Every read lists the file's `w:tbl` elements: two for each pair, one for `sdt` (the other is in the control) and for
  `cell`, and none for `header-part` (in the header).

Word's answers decide D1 to D4.

### 4.1 Phase 0's results

**The run:**
- **When:** 14 December 2026, 11:49:21 to 12:06:54 AEDT, on Word 16.0.20326.20440 (Windows) with bridge `958f35f`, to-vm 995.
- **Outcome:** all 44 jobs opened silently, every script answered, and every write reported done with no error.
  This was between the portfolio's two controls, both silent.
- **Inputs and scripts:** the staged set's, byte for byte.
- **Where:** each job's report (`check-result.json`) and Word's save are copied into `test/touching-tables/results/`
  with a SHA-1 manifest.

**Reads: Office JS lists Word's tables, not the file's.** On every probe R3 joins, `body.tables` lists one table holding
both tables' rows, and `getOoxml()` gives one `w:tbl`:
- most pairs: one table of 4 rows;
- `header`: 71 rows;
- `header-b`: 72 rows.

On every probe R3 keeps apart, it lists two: `style`, `layout`, `layout-reversed`, `bidi`, `float`, `delmark`,
`header-style` and `sdt`. That is docx4j CR-098 §2.2 and §2.4's table, probe for probe, for all 36.

The shim lists the file's `w:tbl` elements: two for every pair.

**Two other differences in the reads:**
- **`sdt`:** Office JS lists both tables, the one inside the block content control included. The shim lists only the
  body's own.
- **`cell`:** both list the outer table only, so the nested pair isn't seen by either.

**Writes:**

| Job | Word: the blocks after, and Word's save | The shim |
|---|---|---|
| `tt-w01` `body.insertTable` Start | `N p A p B p`: a paragraph after the new table | `N A p B p`: touching A |
| `tt-w02` `body.insertTable` End | `A p B p N p`: after the final paragraph, a new final paragraph after it | `A p B p N`: the body ends in the table |
| `tt-w03` A's `insertTable` After | `A p N p B p` | not supported |
| `tt-w04` B's `insertTable` Before | `A p N p B p` | not supported |
| `tt-w05` B's `insertTable` After | `A p B p N p` | not supported |
| `tt-w06` delete the only paragraph between A and B | `A+B p`: **one table** of 4 rows, in Office JS's list and in Word's save (one `w:tbl`) | not supported; `Paragraph.delete` leaves two touching `w:tbl`s |
| `tt-w07` `insertHtml` of two tables at the End | `A p B H p J p`: the first pasted table straight after B, kept apart from it by R3 (`H` is autofit, `B` fixed); **between the two pasted tables an empty paragraph whose mark is hidden**, `<w:p><w:pPr><w:rPr><w:rFonts w:eastAsia="Times New Roman"/><w:vanish/></w:rPr></w:pPr></w:p>` | not supported |
| `tt-w08` `insertOoxml` of two touching tables at the End | `A p B+X+Y p`: the package's tables straight after B, and all three **one table** of 6 rows, in the list and in the save | `A p B X Y p`, three touching `w:tbl`s |

**So:**
- Word's `insertTable` never writes a table against a table. It puts a paragraph between, wherever it inserts.
- Its `insertHtml` separates two pasted tables with a paragraph, as section 3 does, though with a hidden mark where
  section 3 writes a plain `<w:p/>`.
- Its `insertOoxml` writes the fragment as given, and what touches then joins.
- Deleting the paragraph between two tables joins them.

## 5. Decisions

All five were decided as recommended (Jason: "decisions as recommended", 15 December 2026).

| # | Question | Options | Status |
|---|---|---|---|
| D1 | What `Body.tables` and the other readers count | (a) `w:tbl` elements, as now; (b) Word's tables, by R3: a run of touching tables that R3 joins is one `Table`, its rows theirs in order | **Decided (b)** (15 December 2026), recommended since phase 0: Office JS lists Word's tables on all 36 probes (section 4.1), and the shim promises Office JS's surface. The view spans several `w:tbl` elements, so `rows`, `getCell`, `values` and the writers need a design of their own, a section here before it's built |
| D2 | `Body.insertTable` beside a table | (a) as Word's `insertTable` writes it: at the Start the table and then an empty paragraph, at the End after the final paragraph with a new final paragraph after it; (b) an empty paragraph between, as section 3 | **Decided (a)** (15 December 2026), measured (`tt-w01`, `tt-w02`) |
| D3 | `insertOoxml` and `insertXml` of, or beside, a table | (a) as given; (b) as Word's `insertOoxml` writes it | **Decided (a)** (15 December 2026): Word's is as given too (`tt-w08`), and the shim already places it as Word does. What touches then joins in the readers, by D1 |
| D4 | Deleting the only paragraph between two tables | (a) as Word does: the paragraph goes, and the two tables are one, read so by D1; (a2) the same, and the two `w:tbl` elements written as one, as Word's save writes them; (b) refused | **Decided (a)** (15 December 2026), not (a2): Word's save merges them, but (a) keeps the file's tables as they were and D1 reads them as Word does |
| D5 | The paragraph section 3 writes between two pasted tables | (a) a plain `<w:p/>`, docx4j-markdown's form (Jason's ruling for docx4j); (b) Word's `insertHtml` form, an empty paragraph whose mark is hidden (`w:vanish`, `tt-w07`) | **Decided (a)** (15 December 2026) for now, as docx4j's, with Word's form reported to docx4j-76; if docx4j moves to (b), this follows |

D6 to D11 come from phase 1's design (section 7, 21 December 2026). D11 was decided (a) on 21 December 2026, and D6 to D10 as recommended on 22 December 2026 (Jason: "CR-038 decisions as recommended"), after phase 0b measured D6 to D9 (section 7.10).

| # | Question | Options | Recommendation |
|---|---|---|---|
| D6 | A table inside a block-level content control | (a) `Body.tables` lists it, as Office JS does (`sdt` probe), going into block-level controls and custom XML blocks but not cells; (b) the body's own tables, as now | **Decided (a)** (Jason: "CR-038 decisions as recommended", 22 December 2026): phase 0b measured it (section 7.10): Office JS lists a table in a control, at any depth, as the body's and as a cell's, and joins touching tables inside a control |
| D7 | Effective formatting in a joined table | (a) one context over the parts, with A's `w:tblPr`, and rows indexed and counted across the parts, as Word draws one table and docx4j's PDF output reads it; (b) each part its own context, as the text model and docx4j's model read it | **Decided (a)**, with each row under its own part's `tblLook` (Jason: "CR-038 decisions as recommended", 22 December 2026): phase 0b measured both (section 7.10, `tt-b01` to `tt-b04`) |
| D8 | Word's row-level split (CR-098 §2.3) | (a) not in phase 1: a `Table` spans whole `w:tbl` elements, and the split is a recorded difference; (b) a `Table` over row ranges of `w:tbl` elements | **Decided (a)** (Jason: "CR-038 decisions as recommended", 22 December 2026): only a compare makes such a table, and (b) makes every write split-aware. Word's rule is settled: `tt-b11` showed docx4j's was wrong, docx4j's round rowsplit-w1 measured the rest, and its `4e947dc5a` follows it (section 7.10) |
| D9 | Column writes on a joined table | (a) applied to every part where the parts share one grid (the same column boundaries), else refused with `GeneralException`; (b) one grid made from the union of the parts' grids, as docx4j's join makes it | **Decided (a)** (Jason: "CR-038 decisions as recommended", 22 December 2026): it is Word's own behaviour, refusal included (`tt-b13` to `tt-b16`, section 7.10) |
| D10 | `Table.nestingLevel`, and `Table.getParagraphAfter` and `getParagraphBefore` | (a) add them (WordApi 1.3), since phase 0's scripts read `nestingLevel` and `tt-w06` calls `getParagraphAfter`; (b) leave them out | **Decided (a)** (Jason: "CR-038 decisions as recommended", 22 December 2026): small, and `tt-w06` can then run through the shim as Word ran it |
| D11 | Phase 0b | (a) run it, an Office JS round for the measurements D6 to D9 and D2's open cases contemplate (section 7.8); (b) build without it | **Decided (a)** (21 December 2026; Jason: "order the measurements those decisions contemplate"): 27 jobs, ordered |

D12 to D15 come from the editor's use (section 7.11, 22 December 2026). D14 was decided (a) first (Jason: "order the VBA job"), and D12, D13 and D15 as recommended the same day (Jason: "CR-038 decisions as recommended"). D4 stays (a).

| # | Question | Options | Recommendation |
|---|---|---|---|
| D12 | The rule, for the editor | (a) section 7.1's `apartBecause` and `tableRunsOf` exported from `./model`; (b) the editor ports docx4j's rule itself | **Decided (a)** (Jason: "CR-038 decisions as recommended", 22 December 2026): one port, held to phase 0's 36 probes |
| D13 | Joining two tables | (a) a helper writing one `w:tbl` as Word's save writes it (section 7.11), which the editor's delete calls; (b) the editor writes the join itself; (c) no join: the editor leaves the tables touching, as D4 (a) does here | **Decided (a)** (Jason: "CR-038 decisions as recommended", 22 December 2026): phase 0's saves give Word's form, so the editor shows the table Word shows and writes what Word's save writes. The split round confirms it: Reject All of a tracked split writes that form (section 7.11) |
| D14 | Splitting a table | (a) a helper writing Word's Split Table form, measured first by a Word script job calling VBA's `Table.Split` (a new kind of bridge job, Jason at the VM; section 7.11); (a2) the same, measured by running the command by hand in Word; (b) a plain `<w:p/>` between the two tables, section 3's form, unmeasured | **Decided (a)** (22 December 2026; Jason: "order the VBA job"). The round `core-ts-table-split` ran the same day (section 7.11): a plain `<w:p/>` between, the second half's `w:tblPr` the first's with its rows' `w:tblPrEx`, each grid its own, only the mark tracked |
| D15 | Deleting the paragraph between two tables R3 keeps apart | (a) measure it first with a short Office JS round; (b) leave the tables touching, as R3 reads them | **Decided (a)** (Jason: "CR-038 decisions as recommended", 22 December 2026): only `tt-w06`'s like tables are measured. The round is section 7.12's |

D16 came from the editor after phase 1 was built (22 December 2026). It is decided, and built (section 7.13).

| # | Question | Options | Recommendation |
|---|---|---|---|
| D16 | What `outline()` shows of a joined table, whose parts the text model reads as two tables | (a) as now: one entry per `w:tbl`, the text model's and docx4j's, while `Body.tables` and every `Table` read one table; (b) the entries as now, each part's naming the `Table` it is read as (an added field, such as the first part's address); (c) one entry per `Table`, at the first part's address, its rows counted across the parts | **Decided (b)** (Jason: "D16: add the outline field that names the joined table", 22 December 2026). The editor's companion showed an agent two tables from the outline, and a `delete` through a `Table` made over either part removed both, as Office JS's does (tt-b25). (b) says so without moving the text model off docx4j's reading: `OutlineTable.joinedTable` |

## 6. Tests and phases

- **Section 3:** done (2026-12-13).
- **Phase 0:** done 2026-12-14 (section 4.1).
  - `test/touching-tables/build.mjs` writes the template and every script byte for byte.
  - `gold-w19/` holds docx4j's 36 inputs.
  - `results/` holds each job's report, Word's save and the trimmed `result.json`, under a SHA-1 manifest.
  - Phase 1's tests run each job's own script through the Word shim on the same input and hold it to Word's report,
    as `table-shading.test.mjs` does.
- **Phase 1:** D1 to D5 as decided (15 December 2026), each held to phase 0's results, and D6 to D10 as decided (22
  December 2026), each held to phase 0b's. Designed in section 7. Implemented 22 December 2026 (section 7.13).
- **The editor's helpers** (section 7.11, D12 to D15, decided 22 December 2026): the rule exported, a join writing Word's
  save form and a split writing Word's Split Table form, held to phase 0's saves and the split round's, and the delete to
  D15's round (section 7.12, run 22 December 2026). Implemented 22 December 2026 (section 7.13).
- **Phase 0b:** done 2026-12-21 (D11 (a); sections 7.8 and 7.10): the Office JS round `core-ts-touching-tables-0b`, 27
  jobs, all silent. `test/touching-tables/build-0b.mjs` writes the templates and every script byte for byte, and
  `results-0b/` holds each job's report, Word's save and the trimmed `result.json` under a SHA-1 manifest. Phase 1's tests
  run each job's own script through the shim and hold it to Word's report, as for phase 0's.

## 7. Phase 1's design (2026-12-21)

Jason asked for it on 21 December 2026 ("CR-038 design phase 1"). D1 (b) is most of the work. D2 is a change to one
writer. D3, D4 and D5 need nothing built: D3 and D4 leave the file as it is and let D1's readers join what then touches,
and D5 is section 3. Six new choices, D6 to D11, are in section 5's table. Each subsection below says which one decides it.

### 7.1 The rule

A new module, `src/model/content/touchingTables.mts`, ports docx4j `TouchingTables`' decision. It does not port docx4j's
join, which rewrites a copy of the document for drawing.

**`apartBecause(a, b, defaultTableStyleId)`** is docx4j's `apartBecause`, clause for clause. It gives the first property
that keeps two `w:tbl` elements apart (`tblStyle`, `tblpPr`, `bidiVisual`, `tblLayout`, `tblPrChange`), or nothing
where Word joins them:
- **No `w:tblStyle`** means the default table style. `PropertyResolver` already reads that id, and it becomes public
  (`defaultTableStyleId`). A body read before its package has built a resolver compares the ids as written: a body
  made outside a package, or `pkg.body` on a loaded package before any `getBody()`. Recorded, since it can join or
  split one pair differently by load state, where one table names the default style and the other names none. Word
  joins such a pair (`td-03`, section 7.12), so the build reads the default style's id from the styles part in every
  load state.
- **`w:tblpPr`:** every attribute is compared, as docx4j's `sameFloat` does.
- **The effective layout** is the table's own `w:tblLayout`. Where it states none, it is the old one in its
  `w:tblPrChange`, except where Word drops that change on open. Word drops a change whose old layout is fixed when the
  table has fewer than two of the three structure changes: a tracked change of its grid, of a row, or of a cell (docx4j
  `dropsLoneChange`, from docx4j CR-032 phase 6 step 3 and bridge round gold-w24). Such a table reads autofit, and its
  change doesn't count for R3's last clause. Word drops a lone change whose old layout isn't fixed too (`td-07`, section
  7.12), where docx4j kept it. docx4j now drops any `w:tblPrChange` on a table with fewer than two structure changes,
  whatever the layouts (`3d34a104c`, 22 December 2026; Jason: "Fix the lone table-property change"; CR-098 §2.3,
  "Corrected 2026-12-22: which tracked changes Word keeps"). The port takes that rule, so R3's last clause applies only
  to changes Word keeps.

**`tableRunsOf(items)`** lists a block list's runs. A run is a `w:tbl` and the tables after it that R3 joins.
- **What may stand between:** only `w:bookmarkStart` and `w:bookmarkEnd`, as docx4j's `next` allows. Any other markup
  keeps tables apart, as in docx4j. That is unmeasured.
- **Chains:** each decision is between neighbours as the document has them, as in docx4j. In A, B, C, B's own
  properties decide whether C joins.
- **Branches:** the list is the one a reader sees. A kept block-level `mc:AlternateContent` reads as its selected
  branch's blocks (CR-013), so a table in a branch joins a table beside the element, as it does once Word resolves the
  branch on open. Both load routes give the same runs.

**`tableRunOf(element, container, body)`** is the run holding a given `w:tbl`. It is found by walking that table's
neighbours both ways, and nothing is cached, as everywhere in the content API.

**Untouched:** the text model, the tracked-change listing and resolve-all, `outline()`, the inspector and every
golden. They read `w:tbl` elements, as docx4j's model does. docx4j applies R3 only in its PDF and HTML output.

### 7.2 A `Table` over several `w:tbl`

**Construction.** `Table` keeps its constructor, `(element, container, parentBody)`, and reads its run from where
`element` stands. So every place that makes one gets Word's table:
- `Body.tables` and `Body.insertTable`;
- `cellOf`, behind `TableCell.parentTable`, `Paragraph.parentTableCell` and `Range.parentTable`;
- `ContentControl`'s `ancestorTable`.

**The parts.** A new `parts` member lists each `w:tbl` with the array holding it, in order. `element`, `container`,
`tbl` and `index` are the first part's, since Word's joined table takes A's `w:tblPr` (CR-098 §2.2). A table of one
part is as it is today.

**The listings.** `Body.tables` lists one `Table` a run. `Body.select` maps every part's `w:tbl` to that `Table`.

**Reads:**

| Member | Over a joined table |
|---|---|
| `rows`, `rowCount`, `values`, `text`, `getCell`, `getRange` | every part's rows, in order. `TableRow.rowIndex` and `TableCell.rowIndex` count across the parts |
| `headerRowCount` | the leading header rows across the parts. A header row in B counts only where every row before it is one: in gold-w19b's `header-b` Word draws B's header row once and doesn't repeat it |
| `style`, `styleId`, `styleBuiltIn`, `layoutMode` | the first part's. R3 makes the parts' style and layout agree |
| `shadingColor` on the table, a row or a cell, and every effective read in its cells | D7 (section 7.3) |
| `nestingLevel` | new (WordApi 1.3; D10): 1, plus one for each cell it is in. Phase 0's scripts read it |
| `parentTableCell` | the first part's. Every part is in the same list, so the same cell |
| `inBranch` | true where any part is in a branch |

**Writes** keep a joined table joined, and never leave a part with no rows:

| Member | Over a joined table |
|---|---|
| `style`, `styleId`, `styleBuiltIn` set | every part. Set on A alone, R3 would split B off |
| `values` and `headerRowCount` set | across the rows, as now |
| `shadingColor` set | every part, each written as a table is now |
| `addRows` at the Start or End | into the first or the last part, on that part's columns |
| `TableRow.insertRows` | in the row's own part, on that part's columns |
| `deleteRows`, `TableRow.delete` | across the parts. Untracked, a part left with no rows goes, as Word drops an empty `w:tbl` (CR-098 §2.3). Tracked, every row stays, marked |
| `delete` | every part, or tracked, every part's rows marked. Bookmarks between the parts stay where they are |
| `addColumns`, `deleteColumns`, `TableCell.insertColumns`, `deleteColumn` | D9 |
| every write's `assertWritable` | every part's |

**Addresses name elements and stay so.** A joined table's address is its first part's. B's rows and cells keep the
addresses of B's own `w:tbl` (`body/5/0/1`), while their `rowIndex` counts across the parts (2). This is a difference
between an address and an index, recorded.

### 7.3 Effective formatting in a joined table (D7)

Word draws one table: one first row, banding running on through B, and one last row. docx4j's PDF and HTML output read
it the same way, since they draw the joined `w:tbl` with A's `w:tblPr`.

Under D7 (a), the content API's effective reads in a joined table take a `TableContext` over its parts. The context has
A's `w:tblPr` (style, band sizes), and its rows are indexed and counted across the parts, each under its own part's look. This covers `Font`, a
paragraph's effective properties, `shadingColor`, and the vanish-in-cell rule `Paragraph.text` uses (CR-012 section
32.2).
- **Where:** a new factory beside `PropertyResolver.tableContext(tbl)`, used by the content API.
- **Unchanged:** the `PropertyResolver`'s own API and its 62 goldens, and the text model, which keeps one context per
  `w:tbl` as docx4j's does.
- **Measured** by phase 0b (section 7.10, `tt-b01` to `tt-b04`): Word formats a joined table as one table, and each
  row under its own part's `tblLook`. So the context takes A's style and band sizes and the row index across the parts,
  and each row's look from its own `w:tbl`, as docx4j's join writes B's look as `w:tblPrEx` on B's rows.

### 7.4 A table in a block control (D6)

Office JS's `body.tables` on gold-w19's `sdt` probe listed both tables: A in the body and B inside a block-level content
control. The shim lists only A. Phase 0b (`tt-b07` to `tt-b10`) measured the rest: a table in a control at any depth is
the body's, one in a control in a cell is that cell's, and touching tables inside a control join. Under D6 (a), `Body.tables` also lists the tables in block-level content controls and
custom XML blocks, at any depth, but not those in cells. A control's own `tables` still lists its own. R3 never joins
across a control's edge: a control around either table keeps the two apart.

### 7.5 `Body.insertTable` (D2)

**At the End.** It does what a cell's End already does (CR-002 section 55.6, check 52's case 86):
- the body's last paragraph is split at its end, with the new table between the halves;
- the first half's mark takes its last run's formatting, and is tracked as inserted where tracking is on;
- the paragraph's own mark comes last, after the table.

Word's save of `tt-w02` has that shape. The paragraph before the new table has the edit's rsid, and the final one is
the one Word opened with. Where the body ends in a table, or holds nothing (`createPackage()`'s), the table is followed
by a new empty paragraph. This holds in every `Body`: the main body, a header, a footer, a note, a comment and a
control.

**At the Start.** The table, then a new empty paragraph (`tt-w01`: the paragraph after the new table has the edit's
rsid). That was measured where the body starts with a table. Where it starts with a paragraph, nothing is added:
phase 0b's `tt-b05` measured it. So a paragraph is written only where a table would follow.

**A change callers will see:** `pkg.body.insertTable(..., 'End')` on a new package now leaves an empty paragraph
after the table. The editor and the Python port are told when this is built.

### 7.6 What stays as the file has it (D3, D4)

- `insertOoxml` and `insertXml` write as given, and `Paragraph.delete` and a range's delete delete as now. The readers
  join whatever then touches.
- `getOoxml` and `getXml` of a body, a range or a table give the file's two `w:tbl` elements. Office JS gives one: the
  `blocks` of every joined probe's report. That is D4 (a)'s consequence, recorded.
- A save writes the parts as they are.

### 7.7 Not in phase 1

- **Word's row-level split** (CR-098 §2.3, corrected 2026-12-22; D8). Where a `w:tbl` states no layout, its
  `w:tblPrChange` says fixed and it carries at least two structure changes, Word reads it by rows: a row carrying a
  `w:trPrChange`, or a `w:tcPrChange` in one of its cells, takes the old fixed layout, every other row autofit, inserted,
  deleted or plain, and touching rows of different layouts are separate tables. Only a compare makes such a table. Office
  JS lists Word's split (phase 0b's `tt-b11`), and docx4j follows this rule since `4e947dc5a` (section 7.10). A `Table`
  spans whole `w:tbl` elements.
- **`Table.insertTable` and `insertHtml`.** Phase 0's `tt-w03` to `tt-w05` and `tt-w07` call them, and the shim
  refuses them as unsupported, as it does today.
- **The editor's own writers** (`paste.ts`, `xhtmlbind.ts` and its Markdown import) are the editor's own decisions.
  Its join on delete and a split are section 7.11's.

### 7.8 Phase 0b: a short Office JS round (D11)

A round of about ten `check` jobs through the portfolio's bridge, built by `test/touching-tables/build.mjs` as phase 0's
was:
- **D7, conditional formatting:** two touching tables of one style that formats the first row (bold, shading), the
  last row and banded rows, with `tblLook` turning each on. Each cell's `shadingColor` and its first paragraph's
  `font.bold` are read. A second probe gives B a different `tblLook`, a third a header row in each table
  (`headerRowCount`).
- **D2's open case:** `body.insertTable` at the Start where the body starts with a paragraph.
- **Writes on a joined table**, each followed by Word's save, to hold the shim's answers: `addRows` at the End,
  `deleteRows` across the boundary, `style` set, `getCell(2, 0).value` set, and `delete`.

The rest of phase 1 doesn't wait for it. D7 and the Start case are built once it has run.

**As built and ordered** (21 December 2026; Jason: "order the measurements those decisions contemplate"). It covers what
D6 to D9 and D2's open cases contemplate. D10 needs no measurement, since those members are Office JS's own.
- **The builder:** `test/touching-tables/build-0b.mjs` writes eleven templates and the staging set
  `core-ts-touching-tables-0b`: 27 `check` jobs, each with `formats: ["docx"]`. Two builds are byte-identical, here and
  under `TZ=UTC`.
- **The inputs:** the templates hold `createPackage()`'s parts and purpose-built blocks. The D9 jobs and the writes on a
  joined table use gold-w19's `touching-tables-same.docx` and `touching-tables-grid-shift.docx`, already copied under
  docx4j-76's leave.
- **What every script reports:**
  - `body.tables`: each table's `rowCount`, `nestingLevel`, `values`, `headerRowCount`, `style`, `shadingColor` and
    `getRange('Whole').text`, each in a sync of its own;
  - the paragraphs' `tableNestingLevel`;
  - the body's blocks from `getOoxml()`, a control's own blocks within it;
  - for a write, all of that before and after it.
- **The jobs:**
  - **D7** (`tt-b01` to `tt-b04`): two touching tables of a style (`TouchCF`) that formats the first row (bold,
    C00000), the last row (italic, 0070C0) and banded rows (D9D9D9 with green text, FFF2CC), three rows each, with
    `tblLook` on for each. Each row's `isHeader` and shading, and each cell's shading, value and first paragraph's bold,
    italic and colour, are read. The variants are B's `tblLook` all off, the two kept apart by a paragraph (the
    control), and each first row a header row.
  - **D2** (`tt-b05`, `tt-b06`): `body.insertTable` at the Start where the body starts with a paragraph, and at the End
    where the final paragraph holds text.
  - **D6** (`tt-b07` to `tt-b10`): a block control holding a table; a control in a control holding one; a table whose
    cell holds a control holding one; and a control holding two touching tables. Each control's tables and each cell's
    are also read.
  - **D8** (`tt-b11`, `tt-b12`): a table that states no `w:tblLayout`, whose `w:tblPrChange` says fixed, with two rows
    inserted by tracked change between rows that aren't. `tt-b11` has the grid's, a row's and a cell's tracked changes
    too; `tt-b12`, its control, has the `w:tblPrChange` alone.
  - **D9** (`tt-b13` to `tt-b16`): `addColumns('End', 1)` and `deleteColumns(0, 1)` on `touching-tables-same` (one
    grid) and on `touching-tables-grid-shift` (two).
  - **Writes on the joined table** (`tt-b17` to `tt-b27`), on `touching-tables-same`: `addRows` at the End and at the
    Start; `deleteRows(1, 2)` across the boundary; `deleteRows(2, 2)`, all of B's rows; `styleBuiltIn` set; B's first
    cell's `value`; `values`; `headerRowCount = 3`; `delete()`; `insertRows` before B's first row; and `shadingColor`.
- **Run through the Word shim here first,** each job's own script on its own input. Every script ran and reported. The
  shim reads each `w:tbl` as a table, so `getCell(2, 0)` and the fourth row's `insertRows` fail on two rows.
  `nestingLevel` is refused as unsupported. No table in a control is listed in `body.tables`, nor in its cell's
  `tables`.

### 7.9 Tests

`test/touching-tables.test.mjs`:
- **Phase 0's 36 reads:** each job's own script runs through the Word shim on its own input, and is held to Word's
  report: the tables, `rowCount`, `values` and `nestingLevel`, and the paragraphs' `tableNestingLevel`. `blocks` is
  pinned where it differs (D4).
- **Phase 0's writes:**
  - `tt-w01` and `tt-w02` are held to Word's blocks after the write and to the blocks of Word's save;
  - `tt-w06` and `tt-w08` are held to Word's tables after the write;
  - `tt-w03` to `tt-w05` and `tt-w07`, refused as unsupported, are pinned.
- **R3:** docx4j's `TouchingTablesTest` decision cases, mirrored: each clause, the chain, bookmarks between, other
  markup between, the default style, a lone `w:tblPrChange` and the layout taken from the old properties.
- **Every member** in section 7.2's two tables, on a joined pair, untracked and tracked. Also a pair in a cell, in a
  control, and across a kept branch, by both load routes. D9's refusal, and no part ever left empty.
- **Phase 0b's 27 jobs** the same way (section 7.10): each script through the shim on its own input, held to Word's report.
- **The suite:** of the 1,674 `.docx` files under `test/`, only one outside `touching-tables/` holds a touching pair:
  `text-extraction/revisions/cr043/cr043-base.docx`, which `readers.test.mjs` reads.

**Size.** D1 is three to four days, D2 a day, and phase 0b half a day here plus the bridge's run.

### 7.10 Phase 0b's results

**The run:**
- **When:** 21 December 2026, 12:20:02 to 12:31:38 AEDT, on Word 16.0.20326.20440 (Windows) with bridge `958f35f`
  (to-vm 1047, to-linux 929).
- **Outcome:** all 29 opens were silent, the 27 jobs and both controls, and every script answered.
- **Checked here:** every input, script, page and `job.json` equals the staged set's, and every output its sha256.
- **Where:** each job's report (`check-result.json`), Word's save and its trimmed `result.json` are in
  `test/touching-tables/results-0b/`, with a SHA-1 manifest.

**D7: Word formats a joined table as one table, each part's rows under their own `tblLook`.**
- **Joined** (`tt-b01`): `body.tables` lists one table of 6 rows. A1 is the first row (C00000, bold). A3, A5, B1 and
  B3 are bands in turn (D9D9D9 with green text, then FFF2CC). B5 is the last row (0070C0, italic). So A5 is a band,
  where it would be A's last row, and B1 is a band, where it would be B's first.
- **The control** (`tt-b03`, a paragraph between): two tables of 3 rows, each with its own first and last row.
- **B's `tblLook` off** (`tt-b02`): A's rows are as in `tt-b01`. B's three rows have no format at all, not even B5's
  last row. So a row takes the joined table's row index but its own part's look, as docx4j's join writes B's look as
  `w:tblPrEx` on B's rows.
- **Header rows** (`tt-b04`, each first row `w:tblHeader`): `headerRowCount` is 1. B1's `isHeader` is true, but it is
  formatted as a band and not counted, as section 7.2 has it.

**D2: Word's `insertTable` adds a paragraph only where it must, and splits the final paragraph at the End.**
- **Start, the body beginning with a paragraph** (`tt-b05`): the new table, then `FIRST`. Nothing is added, so a
  paragraph is written only where a table would follow (`tt-w01`), as section 7.5 has it for now.
- **End, the final paragraph holding text** (`tt-b06`): `FIRST`, A, `FINAL`, the new table, then an empty paragraph.
  In Word's save, `FINAL` is in a new paragraph (the edit's rsid), and the empty one after the table is the original
  final paragraph (the rsid Word opened with). That is the split section 7.5 describes: the text before the table, the
  paragraph's own mark after it.

**D6: Office JS lists a table in a block-level control as the body's, and a cell's.**
- **One control holding a table** (`tt-b07`) and **a control in a control** (`tt-b08`): `body.tables` lists the
  table, and every control around it lists it too.
- **A control in a cell** (`tt-b09`): `body.tables` lists only the outer table. That cell's `body.tables` lists the
  table in its control (1), where the shim lists none.
- **A control holding two touching tables** (`tt-b10`): one table of 4 rows, in `body.tables`, in the control's
  `tables` and in `getOoxml()`. R3 joins inside a control.

**D8: Word splits by the rows that carry tracked property changes, not by the inserted rows.**
- **With the structure changes** (`tt-b11`): rows S1 (a `w:trPrChange` and a `w:tcPrChange`), S3 (plain), S5 and S7
  (inserted) and S9 (plain). Office JS lists two tables: S1 alone, then S3 to S9. Word's save writes them so:
  - the first with `w:tblLayout` fixed written in, the `w:tblPrChange` kept, and the grid's change;
  - the second with neither, so autofit.

  docx4j's row rule (CR-098 §2.3) splits where rows change between inserted and not. Here that gives three tables
  (S1 and S3, S5 and S7, S9), and Word's is two. In a compare's output every row that isn't inserted carries a
  `w:trPrChange`, so there the two readings agree. This probe separates them.
- **The `w:tblPrChange` alone** (`tt-b12`): one table of 5 rows. Word's save drops the change and writes no layout,
  as docx4j's `dropsLoneChange` has it.
- **docx4j-76's reading** (21 December 2026): docx4j-76 read Word's save itself and got the same, so `layoutParts` is
  wrong for this shape. It took that to Jason.
  - **The rule that fits all 14 probes** (these two and gold-w24's, docx4j CR-032 §4.6): a row reads the old fixed
    layout when it carries a tracked property change, its own `w:trPrChange` or a `w:tcPrChange` in one of its cells.
    Every other row reads autofit, whether inserted or plain. In gold-w24's `float-split-no-trprchange`, rows with only
    their cells' changes split as fixed rows.
  - **ndb:** its 44 tables of this shape classify every row the same under either rule.
  - **Not measured then:** a deleted row with neither change, and a plain row before a changed one.
- **docx4j's round rowsplit-w1 and fix** (22 December 2026, docx4j-76's report): the round (golden, both controls
  matched) settled the cases left open, and the rule above holds. Whether a row is inserted or deleted doesn't matter:
  - a deleted row with neither change is autofit, and one with a row change is fixed;
  - one cell's change is enough;
  - plain rows before and after changed ones are autofit;
  - an inserted row with a row change is fixed, and keeps the table whole.

  Word's re-save drops all three tracked changes from the autofit parts: the `w:tblPrChange`, the `w:tblGridChange` and
  the cells'. docx4j's fix, `4e947dc5a` (unpushed when recorded), follows the rule and now drops the grid's change there
  too; CR-098 §2.3 has it under "Corrected 2026-12-22". Its `TouchingTablesTest` builds the round's seven tables itself and
  took none of our files. D8's recommendation is unchanged, and nothing here is to build.

**D9: Word writes columns across a joined table with one grid, and refuses where the grids differ.**
- **One grid** (`touching-tables-same`): `addColumns('End', 1)` (`tt-b13`) gives every one of the 4 rows its new
  cell, and `deleteColumns(0, 1)` (`tt-b14`) takes the first cell from each.
- **Two grids** (`touching-tables-grid-shift`): both calls (`tt-b15`, `tt-b16`) fail with `GeneralException`, at
  `Table.addColumns` and `Table.deleteColumns`, and nothing changes. That is D9 (a), refusal included.

**Writes on a joined table (`tt-b17` to `tt-b27`): each as one table of 4 rows, as section 7.2 has it.**

| Job | What Word did |
|---|---|
| `addRows` at the End | after B's last row |
| `addRows` at the Start | before A's first row |
| `deleteRows(1, 2)` | A's second row and B's first went |
| `deleteRows(2, 2)` | all of B's rows went, leaving A's two |
| `styleBuiltIn` set | `style` reads `Table Grid` for all 4 rows |
| `getCell(2, 0).value` set | wrote B's first cell |
| `values` set | wrote all 4 rows |
| `headerRowCount = 3` | across the boundary; Word's save writes `w:tblHeader` on 3 rows |
| `delete()` | both parts went |
| `insertRows('Before')` on row 2 | the new row between A's rows and B's |
| `shadingColor` set | `#FFFF00` |

**Found on the way, beyond touching tables:** three readings where the shim differs from Word's, on every table in the
round. None decides anything here.
- **`Table.style`:** Word reads `Table Normal` for a table with no `w:tblStyle`, where the shim reads `''`.
- **`Table.headerRowCount`:** Word reads 1 for a table with no `w:tblHeader` whose `tblLook` has `firstRow` on. The
  shim reads 0. Every table in the round had `firstRow` on, so whether that is the cause isn't measured.
- **`body.insertTable`:** Word writes `w:tblStyle` `TableGrid` and `tblLook` `04A0`, with the cells' 4508 twips. This
  package writes neither, from CR-002 section 42.5's Insert Table default, measured in Word's dialog, not Office JS.

### 7.11 The editor's use (22 December 2026)

Jason (22 December 2026): "the main use case for this is the editor, which should join tables per the rules when the
content between them is deleted; conversely, the editor could have a UI to split a table into two."

**How the editor holds tables.** It projects each `w:tbl` to one ProseMirror `table` node (`projectTable` in
editor-model's `import.mts`, ED-003 section 3.3), and writes each node back as one `w:tbl` (`rebuildTable` in
`export.mts`). It walks the object tree itself, so section 7.2's `Table` doesn't reach it. Its own `joinBackward` and
`joinForward` join two paragraphs only. Deleting the paragraph between two tables leaves two `table` nodes touching,
written as two touching `w:tbl` elements (the editor's report, 13 December 2026). Word then reads one table where the
editor shows two.

**The rule (D12).** The editor needs section 7.1's `apartBecause` on a public path, so its delete can decide whether two
tables join. The rule takes two `w:tbl` elements and the default table style's id. The editor keeps each imported table's
source element, and a new table's `w:tblPr` on its node.

**The join (D13).** Phase 0's saves already show Word's form.
- Word saved each of the 26 pairs of docx4j's 36 inputs that R3 joins as one `w:tbl`, and the pair in a cell too. It kept
  each of the 8 pairs R3 keeps apart as two.
- The one `w:tbl` takes A's `w:tblPr`.
- It has one grid holding every column edge of both tables. In `tt-r-grid-shift`, A's columns of 4513 and 4513 and B's
  of 4400 and 4626 give one grid of 4400, 113 and 4513; `tt-r-grid-cols`, `tt-r-width` and `tt-r-ind` are the same. Each
  row's cells span that grid with `w:gridSpan`. Where the tables' edges differ, the rows of the one that starts later get
  `w:gridBefore`, and the rows of the one that ends sooner get `w:gridAfter` with `w:wAfter` (`tt-r-ind`, `tt-r-width`).
- What B's `w:tblPr` states differently goes on each of B's rows as a `w:tblPrEx`: borders, cell margins, `w:jc`,
  `w:tblLook`, `w:shd` and cell spacing. The evidence is `tt-r-borders`, `-cellmar`, `-jc`, `-jc-narrow`, `-look`,
  `-look-styled`, `-shd` and `-spacing`, and phase 0b's `tt-b02` saves the same.

A helper writing this from two `w:tbl` elements serves the editor's delete. It needs only the tree, so this
repository's dividing rule would put it in the objects package; it is proposed here, beside the rule and
`tableColumns.mts`'s grid arithmetic. Under D4 (a), this package's own `Paragraph.delete` leaves two `w:tbl` elements that
read as one, where the editor would write one. Word reads both forms as one table, so only the file's form differs. D4
stands; the helper would make (a2) cheap if Jason moves it.

**The split (D14).** Word's Split Table command (Layout, Split Table) splits a table above the selected row. Whatever
its form, something has to stand between the two tables, or R3 joins them again when Word opens the file. Office JS has no
split: `Word.Table` has `mergeCells`, and nothing that splits. So Word's form is unmeasured here:
- what stands between the two tables (a paragraph, presumably), and its properties;
- what each table's `w:tblPr` and grid keep;
- what becomes of a `w:tblPrEx` on the second table's rows, such as a joined table's B rows.

docx4j doesn't measure it either (docx4j-76, 22 December 2026): not its CRs, its fidelity register or the bridge rounds.
ED-017's `table-edge.ps1` probes selections and edits across a table's edge, not a split. What docx4j has measured is a
different operation: the split Word makes on its own save where rows' layouts differ (CR-098 §2.3, round rowsplit-w1). That
split leaves the parts touching, each with the table's whole `w:tblPr` and full `w:tblGrid`. A user's split has
something between, so R3 never rejoins its tables, and none of that applies.

To measure it, a Word script job would call VBA's `Table.Split(row)` or `Selection.SplitTable` on purpose-built tables:
- uniform rows;
- rows with `w:gridBefore` and `w:gridAfter`;
- rows carrying a `w:tblPrEx`;
- a `w:tblHeader` row;
- tracking off and on.

That is a new kind of bridge job, so it needs Jason at the VM. A manual run of the command in Word measures fewer shapes.
A helper would then write the form measured.

**Ordered** (D14 (a); Jason, 22 December 2026: "order the VBA job"): the round `core-ts-table-split`, one job of the
bridge's `script` verb running a new trusted script, `table-split`, which the VM session writes to the spec in
`test/touching-tables/split/README.md`. `test/touching-tables/build-split.mjs` builds its 11 inputs, the same bytes on every
build: seven templates (plain, a header row, a narrower second half, a vertical merge across the split, a floating table,
a table in a cell, a table in a control) and four copied files (phase 0's Word saves of three joined pairs, with
`w:tblPrEx` rows and a merged grid, and docx4j's touching pair). Its 15 cases make 17 splits, two of them under Track
Changes, each then accepted and rejected.

**Word's split, measured** (round `core-ts-table-split`, 22 December 2026, 08:30 to 08:32 AEDT; Word 16.0.20326.20440,
bridge 958f35f, `table-split` sha256 `7ef197bc…`; one job and both controls silent, the script exiting 0 with no error in
any row). Word's 21 saves, `cases.tsv` and a trimmed `result.json` are in `test/touching-tables/results-split/` under a
SHA-1 manifest. Ids and rsids aside, the findings are:
- **Both calls write the same.** Every split ran by `Selection.SplitTable`, the ribbon's Split Table. `Table.Split(3)`
  (s02) wrote what s01 wrote.
- **Between the tables:** a plain empty paragraph, `<w:p/>`, in Normal, holding nothing from the split row. Row 3's own
  alignment, bold mark and blue run aren't carried. It is the form section 3 writes between pasted tables. In a cell
  (s09) and in a block control (s10) it stands in the cell and the control.
- **Before row 1** (s03): the paragraph goes above the table, which stays one table.
- **Each half's `w:tblPr`** is the table's whole: its style, width, layout and look, and a floating table's `w:tblpPr`
  in both halves (s08). Word's save writes a `w:cnfStyle` on each half's first row, as on any first row its look formats.
- **A `w:tblPrEx`** on the rows below becomes the second table's `w:tblPr`, and the rows keep none.
  - In s12, B's `w:tblLook` 0000 is the second table's.
  - In s11, B's borders, all `none`, leave the second table with no `w:tblBorders`. That reads as none, since it has
    no style.
- **Each half gets a grid of its own columns.**
  - Where the half's cells fill the table's width, its grid is their widths. In s13, A's half has 4513 and 4513 and B's
    has 4400 and 4626, the joined grid's 113-twip column gone.
  - Where they don't (s06: two cells of 3000 with a `w:gridAfter`), the grid is two columns of 4513, the table's 9026
    shared. The cells keep `w:tcW` 3000 and lose the `w:gridAfter` and `w:wAfter`.
  - That is one probe each.
- **The header row** (s05) stays in the first half. The second half doesn't repeat it.
- **A vertical merge across the split ends there** (s07). The first half's cell keeps its text and loses its
  `w:vMerge`, and the continuation in the second half becomes a plain empty cell.
- **Touching `w:tbl` elements:**
  - A split at their boundary (s14) leaves two tables with the paragraph between.
  - A split inside the first (s15) leaves the rest of the first and all of the second saved as one `w:tbl`, as Word's
    save joins them.
- **Under Track Changes** (s01, s11), the one revision is the paragraph's mark, inserted (`w:ins` in the mark's `w:rPr`).
  The tables' properties change unrecorded.
  - Accept All leaves exactly the untracked split.
  - Reject All takes the paragraph away and the tables join again, saved as one `w:tbl`. s11's is the joined original
    exactly, B's rows' `w:tblPrEx` back.

So a split as Word writes it, which D14 (a)'s helper would write:
- a plain `<w:p/>` before the row;
- the second table taking the first's `w:tblPr` with the row's `w:tblPrEx` merged in;
- each half's grid made from its own cells;
- a vertical merge ended at the split;
- the header row left in the first half;
- under tracking, the paragraph's mark inserted.

A join undoes a split, Reject All shows: R3 joins the two halves, and Word's save writes the join form above.

Not measured:
- rows below the split carrying different `w:tblPrEx`;
- a `w:tblPrEx` stating what the table's style sets;
- a half whose cells fall short of a table width given in `pct` or `auto`.

**Unmeasured for the join (D15):** deleting the paragraph between two tables that R3 keeps apart. Phase 0's `tt-w06`
deleted it between two alike tables. A short Office JS round measures the rest: `paragraph.delete()` between tables of
different styles, layouts, floats and directions.

**D8 is unaffected.** Only a compare makes Word's row split, and the editor never makes one.

### 7.12 D15: deleting the paragraph between tables R3 keeps apart

D15 (a) (Jason: "CR-038 decisions as recommended", 22 December 2026) measures this before the editor's join is built.
Phase 0's `tt-w06` deleted the paragraph between two alike tables, and Word joined them. The editor's delete meets every
pair, so the round asks what Word does where R3 keeps the two tables apart: whether the delete is refused, the tables
left touching, or joined with one table's properties.

**The round:** `core-ts-touching-tables-delete`, 9 Office JS check jobs, as phase 0's (the `check` verb, Word saving the
copy). `test/touching-tables/build-delete.mjs` writes the templates and every script byte for byte. Each template is P0,
table A, an empty paragraph, table B, P1, phase 0's table with one difference. Each job reads Office JS's tables (rows,
nesting, style, values), the paragraphs, the tracked changes, and the body's blocks with the `w:tblPr` members R3 reads.
It then deletes the paragraph between with `A.getParagraphAfter().delete()`, `tt-w06`'s call, and reads them again.

| Job | A and B | R3 |
|---|---|---|
| `td-01-alike` | alike: the control, `tt-w06` again | joins |
| `td-02-style` | A in TableGrid, B in no style | apart |
| `td-03-default-named` | A naming TableNormal, the default table style, B naming none | joins; section 7.1's corner |
| `td-04-layout` | A fixed, B autofit | apart |
| `td-05-float` | B floating (`w:tblpPr`) | apart |
| `td-06-bidi` | B right to left (`w:bidiVisual`) | apart |
| `td-07-changes` | each with its own `w:tblPrChange`, the old properties stating no layout, so that Word keeps both changes | apart |
| `td-08-alike-tracked` | `td-01`'s, deleted under Track Changes | joins once accepted |
| `td-09-style-tracked` | `td-02`'s, deleted under Track Changes | apart |

Every script ran through the shim. It reads all but `nestingLevel` and refuses `getParagraphAfter` as unsupported, as it
does today; D10 adds both. Office JS's delete is the API's, and the editor's delete key may differ in Word's UI. That
difference is unmeasured.

**Results** (22 December 2026, 08:45 to 08:49 AEDT; Word 16.0.20326.20440, bridge 958f35f; the VM's go 937; all 9 jobs
and both controls silent, every delete done without error). Each job's report, Word's save and a trimmed `result.json`
are in `test/touching-tables/results-delete/` under a SHA-1 manifest.
- **Where R3 joins, the tables join** (`td-01`, `td-03`). Office JS lists one table of 4 rows, and Word's save writes one
  `w:tbl`, as `tt-w06` found.
- **Where R3 keeps them apart, the paragraph goes and the tables stay two, touching** (`td-02` style, `td-04` layout,
  `td-05` float, `td-06` direction). Office JS lists two tables, and Word's save writes two `w:tbl` elements with nothing
  between, each with its own properties. Word neither refuses the delete nor restyles a table.
- **Under Track Changes** (`td-08`, `td-09`), the paragraph stays, its mark deleted (`w:del` in the mark's `w:rPr`). Office
  JS lists one change, Deleted, `"\r"`, and the two tables, apart while the deleted mark stands, as docx4j's `delmark`
  probe reads.
- **A table naming the default table style reads as one naming none** (`td-03`, section 7.1's corner). Before the
  delete, `getOoxml` already gives A no `w:tblStyle`. Word's save writes none, and Office JS reads `Table Normal` for both.
  So R3 compares by the default style's id however a table names it, and the rule needs that id whatever the load state.
- **Word drops a lone `w:tblPrChange` whose old layout isn't fixed too** (`td-07`). Both tables' changes (the old
  properties a different width, stating no layout, and no structure change) were gone before the delete: `getOoxml` gave
  neither table a `w:tblPrChange`. The two tables, then alike, joined. docx4j's `dropsLoneChange` drops a change only
  where its old layout is fixed, so its R3 keeps this pair apart, by the last clause, where Word joins it. Every Word save
  here of a table with a `w:tblPrChange` and fewer than two structure changes has lost it: `tt-r-tracked-old`,
  `tt-r-tracked-deleted`, `tt-b12` and `td-07`. Only `tt-b11`, with its structure changes, kept one. R3's last clause,
  for changes that survive, stays unmeasured.
  - **docx4j-76 agrees** (22 December 2026). The rule the evidence gives is that Word drops any `w:tblPrChange` on a
    table with fewer than two of the grid's, rows' and cells' changes. R3's last clause then applies only to changes that
    survive, the compare-shaped ones its census evidence came from.
  - On docx4j's corpora the broader drop moves nothing: 8 tables carry a lone change, none with an old fixed layout,
    and in each of the 8 touching pairs where both tables carry a change, both have at least two structure changes.
  - Fixed in docx4j `3d34a104c` (22 December 2026; Jason: "Fix the lone table-property change"), with
    `TouchingTablesTest.loneChangesDroppedAndJoined` building the shape. No corpus join moves.

**For the editor's delete** (D13):
- Where R3 joins, the paragraph between two tables goes and the tables join, written in the join form.
- Where it doesn't, the paragraph goes and the tables are left touching, as Word leaves them.
- Under tracking, the mark is deleted and the tables stay apart until it's accepted.

### 7.13 Phase 1 and the editor's helpers, as built (22 December 2026)

Jason (22 December 2026): "build CR-038's phase 1 and the editor's helpers". Built as section 7 designs it; what the build
had to choose is below, and nothing else departs from the design.

**The rule** (`src/model/content/touchingTables.mts`, section 7.1):
- `apartBecause(a, b, defaultTableStyleId)` takes the two `w:tbl` values, since the drop rule needs the whole table. It
  gives docx4j's clause names (`TablesApart`).
- `keptTablePropertiesChange(tbl)` is docx4j `3d34a104c`'s drop rule as a read: the `w:tblPrChange` Word keeps, or none
  where the table carries fewer than two of its grid's, rows' and cells' changes. The file keeps the change; only Word's
  save drops it. `layoutOf(tbl)` is the effective layout R3 compares.
- `tableRunsOf(items, defaultTableStyleId)` and `tableRunOf(element, container, defaultTableStyleId)`, the latter walking
  the reader's blocks both ways from the table, into and out of a kept `mc:AlternateContent`'s selected branch through the
  `PARENT` links. A table in a branch no reader takes is a run of its own.
- **The default table style in every load state** (`defaultTableStyleIdOf(pkg)`): the `PropertyResolver`'s where it is
  built; else the styles part's live contents where it is unmarshalled (`createPackage`, `unmarshalAll`); else the id
  `MainDocumentPart.getContents()` notes when no resolver is built, reading the styles part privately
  (`notedDefaultTableStyleId`). `getBody()` builds the resolver instead and notes nothing.

**A `Table` over several `w:tbl`** (`Table.mts`, section 7.2):
- **`parts`** (each a `TableRunPart`; `TablePart` is the SpreadsheetML part class's name) is read afresh on every access.
  So `element`, `container`, `tbl` and `index` are getters now, the first part's. A `Table` made from B's `w:tbl` is the
  joined table, its `element` A's.
- **Every member of section 7.2's two tables** is as designed. An untracked `deleteRows` or `TableRow.delete` that leaves
  a part with no rows takes that part's `w:tbl` away, unless every part is left empty. Then the first stays, as a table
  of no rows always did.
- **D9's "one grid"** is the parts' `gridWidthsOf` alike, column for column. Otherwise `GeneralException`, before
  anything changes, from `addColumns`, `deleteColumns`, `TableCell.insertColumns` and `deleteColumn`.
- **D10:** `nestingLevel` counts the `w:tc` elements up the `PARENT` links. `getParagraphAfter` and `getParagraphBefore`
  take the paragraph either side in document order in the table's own body, and throw `ItemNotFound` at its edge.

**D7** (`properties/table.mts`): `TableContext` takes one `w:tbl` or several. Over several, the rows are indexed and counted
across the parts, and a later part's rows are under its own look (`lookOfRow`). `PropertyResolver.tableContextOver(parts)`
makes one. The content API's effective reads take it through `cellContextIn(resolver, p, pkg)`, in `Paragraph`,
`spanEdits` and the shading reads. `Paragraph.text`'s hidden runs take it through `vanishedInCell(p, tableContextOf)`'s
new argument, which `Body.hiddenRuns` passes. `cellContextOf(p)` and the text model are unchanged.

**D6** (`Body.tables`): into `w:sdt` and `w:customXml` blocks at any depth, a run never crossing their edge. A cell's
body is a `Body`, so a cell's tables include one in a control in the cell (tt-b09).

**D2** (`Body.insertTable`): at the End, after the body's last block where it is a paragraph, then that paragraph split
by `keepCellMarkLast`, unless the cell's own End rule has split it already. Elsewhere at the End, and at the Start where
the next block, past bookmarks, is a table or there is none, a new empty paragraph follows the table, inserted with it,
so tracked with it.

**The editor's helpers** (`src/model/content/tableJoin.mts`, section 7.11). They are tree functions, and nothing in the
content API calls them (D4 (a) stands).
- **`joinTables(a, b, { styles, between })`** returns a new `w:tbl` element and leaves both inputs untouched. Where they
  can't be put on one grid (no grid, or a row past its own) it returns undefined. The choices it makes:
  - **B's place:** at its indentation from A's where both are fixed, as docx4j's join places it (tt-r-ind's save gives B's
    rows `w:gridBefore`, A's `w:gridAfter` and `w:wAfter` the indentation); otherwise from A's left edge.
  - **`w:wBefore`** is written only where it isn't 0, which is Word's form.
  - **B's differing properties** go in a `w:tblPrEx` on each of B's rows, as Word's save writes them. That includes
    shading, where docx4j's drawing join paints B's cells. The alignment and spacing go in the row's `w:trPr` too, also
    as Word's save writes them.
  - **B's header rows are kept** as Word's save keeps them (tt-r-header-b), where docx4j's drawing join makes them plain.
  - **Bookmarks between** go to the start of B's first paragraph, docx4j's choice. Word's save drops them.
  - **B's own `w:tblPrChange` and `w:tblGridChange` are not kept.**
- **`splitTable(tbl, rowIndex, { tracker })` and `splitTableAt(element, container, rowIndex, { tracker })`** (in place).
  What they do:
  - The second half's `w:tblPr` takes its first row's `w:tblPrEx`.
  - A vertical merge across the split ends there. The restart left alone above it loses its `w:vMerge`. The continuation
    below becomes a plain cell, or a restart where the merge goes on.
  - Each half is re-gridded from its own cells. Where a half's cells don't fill a table width in twips, it gets equal
    columns sharing the width (s06's one probe). A width not in twips leaves the grid as it is.
  - A row in a row-level control or `mc:AlternateContent` is refused (unmeasured).
  - Row 0 puts the paragraph above the table, with `first` undefined.
  - `ParagraphMarkTracker` is the two methods of `ChangeTracker` a tracked split or delete needs. The editor can pass its
    own.
- **`deleteParagraphBetweenTables(container, index, options)`** takes a paragraph standing between two tables, with only
  bookmarks either side. It returns `'joined'`, `'touching'` (also where the tables can't be put on one grid) or
  `'marked'`.

**Exported from `./model`** (D12): `apartBecause`, `tableRunsOf`, `tableRunOf`, `keptTablePropertiesChange`, `layoutOf`,
`isBookmark`, `readerBlocks`, `defaultTableStyleIdOf`, `defaultTableStyleIn`, `tablePartsOf`, `joinedTableContextOf`,
`cellContextIn` and the four helpers with their types. The subset gains `Table.nestingLevel`, `getParagraphAfter` and
`getParagraphBefore`.

**Tests** (`test/touching-tables.test.mjs`, 107 at phase 1, 123 since section 7.14):
- **The rounds' files.** Every file of the five directories is checked against its manifest. Each job's script and input,
  as the build scripts make them, have the SHA-1 Word was given.
- **The rounds' scripts.** Each of phase 0's 44 jobs, phase 0b's 27 and the delete round's 9 runs its own script through
  the shim on its own input and is held to Word's report.
- **Word's `insertTable` saves.** The saves of tt-w01, tt-w02, tt-b05 and tt-b06 are held to Word's, block for block.
- **R3.** docx4j `TouchingTablesTest`'s decision cases: same, runOfThree, styleSame, floatSame, exceptionsJoin, style,
  layout, bidi, floatOne, bookmarkBetween, paragraphBetween, sdtAroundB, runBrokenInTheMiddle, trackedOld, bothChanged,
  loneChangesDroppedAndJoined and layoutFromOld. Also: the default style in each load state; a pair across a kept branch
  by both load routes.
- **Section 7.2's members.** Untracked and tracked, with D9's refusal, D7 in `Paragraph.text`'s hidden runs, D6, D2 in a
  cell and tracked, and D10. One part deleted by its rows, the editor companion's route under D16, with `partTbl`
  naming each row's `w:tbl`.
- **D16's outline field.** On `touching-tables-same`, whole and for one block; on every phase 0 input in the markup
  view, each entry naming the table `Body.tables` reads, in cells and controls too, and no other; a part the
  accepted view leaves out; a pair across a kept branch by both load routes.
- **The helpers against Word's saves.** `joinTables` against 27 joined pairs (21 exact). `splitTableAt` against the
  17 splits (15 exact), with Accept All and Reject All of a tracked one. `deleteParagraphBetweenTables` against the 9
  deletes (8 exact).

**Pinned, Word's and not R3's** (each asserted as it stands):
- **Section 7.10's side findings.**
  - `style` 'Table Normal' for a table naming none or the default. Fixed since section 7.14; no longer pinned.
  - `headerRowCount` 1 and the first row's `isHeader` where the look's `firstRow` is on and no row is a header row.
    Measured and fixed since section 7.14; no longer pinned.
  - Word's `insertTable` writing Table Grid. Fixed since section 7.14; no longer pinned.
- **Two Office JS reads.** A table in a content control ends each row `\t\t` in its text and `values`, where this
  package ends it `\r\n`, as for a nested table (check 82). Office JS's `body.getOoxml()` writes an empty paragraph
  before the `w:sectPr`.
- **tt-r-tracked-deleted.** The bridge's Word shows all markup, so Office JS reads B's deleted text.
- **D8's row split** (tt-b11) and **D4**. `getOoxml` and a save keep the file's two `w:tbl` elements.
- **td-07.** The tracked-change listing keeps the lone `w:tblPrChange` elements Word drops on open, as docx4j's listing
  does.
- **Word's save normalising, in the helpers' comparisons.**
  - A direct `w:tblBorders` alike to its table style's is dropped on any save (bandsize, look-styled, style-same).
  - An indented second table's grid is laid out by Word itself (ind, ind-autofit, tracked-deleted). The rows agree, and
    in ind and tracked-deleted A's `w:gridAfter` and `w:wAfter` too.
  - B's all-`none` borders merged into s11's second half are dropped, which reads the same with no style.
  - A `w:tblStyle` naming the default table style is dropped (td-03).
- **Writers left out.** `Table.insertTable` and `insertHtml` (section 7.7) are refused as unsupported.

**Existing tests changed.** Each changed test meets D1, D2 or D6 as designed:
- content-c's table test: D2's paragraph after a table at a new package's End.
- content-c's `insertOoxml` test: four blocks, the source's paragraph split around its table.
- office-js's `Range.getOoxml` test: the range holds D2's empty paragraph.
- picture-binding's three touching tables: one table by R3.
- table-rules: the inserted table touching the cell's table, one table by R3.
- tracking: D2's paragraph after a tracked table at an empty body's End, its mark inserted.

**The suite:** 2,301 of 2,301 on Node 24 at 4 workers, with the part-delete test and D16's two, and typecheck is clean
(22 December 2026).

**The editor's upgrade point** (its report, 22 December 2026). The companion (editor-mcp) builds `new Table(element, container,
body)` over a `w:tbl` it has addressed, for its `delete` and an `edit` Replace at a table. Over a part of a joined table that
is now the whole table, so the delete removes every part, as Office JS's `delete()` does (tt-b25). But the outline it shows
the agent still lists each `w:tbl` (section 7.1), so the agent sees two tables and its delete of one removes both. The
choice is D16's.

The editor's advice on D16 (its message of 22 December 2026, from a review Jason asked for) is (b), with the outline
entry's field found through `tableRunOf`. Its reasons: the agent contract promises that an address names a block and that
the tools act on what `outline` listed; (c) would part `outline` from the text model `read` gives; and the contract's
`joined` field on a paragraph is the precedent. Beside it, the companion deletes only the addressed part, its rows tracked
as deleted, which is what Word's own "delete rows" leaves. The editor starts that fix on its side. Two routes give that
state here, both checked on `touching-tables-same`:
- `TableRow.delete` over the rows whose `partTbl` is the addressed part's. This is the supported route, and the one the
  companion took (branch `companion-table-part`). It relies on `Table.parts` and `TableRow.partTbl`, both public, and a
  section 7.2 test holds the route. Untracked, the
  part goes when it has no rows left. A row in a kept `mc:AlternateContent` branch is refused (CR-013 D4).
- A `Table` built over an array holding only the part. Tracked, its `delete()` marks that part's rows in every branch. But
  this is outside the constructor's contract, which asks for the array holding the element. Untracked, it silently
  changes nothing, and `index` reads 0.

The editor's review also found that the companion's own inserts go through `Body.insertElement`, which writes as given
(D3), so they can write touching tables. Those tables then read as one. `apartBecause` tells the companion beforehand.

**D16, as built** (Jason: "D16: add the outline field that names the joined table", 22 December 2026). `outline()`
keeps one entry per `w:tbl`, as the text model and docx4j read them. Each part of a joined table gains `joinedTable`,
its first part's address, the first's own entry too. A table on its own has none. The text model's reader is unchanged:
after it, `nameJoinedTables` (`model/text/outline.mts`) finds each entry's `w:tbl` by its address and reads its run by
`tableRunOf`, so the field names exactly the table `Body.tables` and `Table` read.
- **A view that leaves a part out.** Where the accepted view drops a part (all its rows deleted,
  `touching-tables-tracked-deleted`), the part it keeps still names the table, as `Body.tables` reads one table of 4
  rows there.
- **Only some blocks** (`select`). An entry names the table by its first part's address, whether or not that part was
  read.
- **The editor's companion** reads the text model (`Texts.of`), not `outline()`. So it computes the same field itself
  (`joined_table`), from `Table.parts`. The editor suggests the text model's table block carry it too. That block is
  docx4j's, field for field (CR-012), so the field would come from docx4j first or be a recorded departure. It is not
  built, and the choice is Jason's.

### 7.14 Section 7.10's side findings (22 December 2026)

Jason, 22 December 2026: "Section 7.10's three findings: fix 1 and 3, run the round for 2".

**Finding 1, `Table.style`: fixed.**
- **Word's reading.** Office JS reads `Table Normal` for a table naming no style (phase 0, phase 0b) and for one naming
  `TableNormal` (the delete round's td-03).
- **This package's reading before.** `''` and `Normal Table`, the stored `w:name`, which the display-name table gave
  for `TableNormal`.
- **Now.** A table naming no style reads the package's default table style's name: `Table Normal`, or a custom
  default's own name, or Word's built-in `Table Normal` where the package has none. `TableNormal`'s display name is
  `Table Normal`. Setting `style` takes either name, with or without the styles part read. `styleBuiltIn` still reads
  `Other` for such a table, as Word's does (the round below, every job).
- **A custom default** (the round's th11): Word reads its own name, `Hr Default`, as this package does. Word's
  `getOoxml()` and its save also write `w:tblStyle` `HrDefault` onto the table that named none. That is Word's
  normalising: this package leaves the table as it is, and the test sets it aside.

**Finding 3, `insertTable`: fixed.**
- **Word's form** (Office JS's `insertTable`, phase 0's tt-w01 and tt-w02, phase 0b's tt-b05 and tt-b06):
  - `w:tblStyle` `TableGrid`;
  - `w:tblW` 0 `auto`;
  - `w:tblLook` `04A0` in both forms;
  - the cells in twips, an equal share each.
- **This package's before.** CR-002 section 42.5 item 7's form, from Word's Insert Table dialog: no style, no
  `w:tblLook`.
- **Now.** `Body.insertTable` writes Word's style and look, and asks for `TableGrid` to be defined on save
  (`requireStyles`, from docx4j's `KnownStyles.xml` where the package lacks it), so the style the table names is in
  the package. Every template of this CR's rounds held Table Grid, so they don't show what Word's insert does without
  it. The editor's two rounds do (22 December 2026, Word 16.0.20326.20440; its fixtures in
  `packages/editor-model/test/fixtures/table-grid/`, uncommitted there):
  - `editor-table-grid` confirms Word's table form above. Word keeps a document's own Table Grid byte for byte.
  - `editor-table-grid-2`: Word's `insertTable` adds Table Grid to a styles part that lacks it (`tg05`), and makes a
    styles part holding it where there is none (`tg06`). Reads alone (`getOoxml()`, `body.tables`) add nothing (`tg07`).
    So Word does what `requireStyles` does here.
  - Word's definition is not `KnownStyles.xml`'s, which `createPackage` writes too. Both have the paragraph spacing
    (after 0, line 240 auto). Word's has `w:uiPriority` 39 and its borders' `w:color` `auto`. docx4j's has
    `w:uiPriority` 59, its borders `000000` with `w:themeColor="text1"`, and a `w:tblInd` of 0 and cell margins of 108
    that Table Normal gives anyway. They draw alike wherever the theme's `text1` is black. This package keeps docx4j's
    definition, one source with `createPackage` and docx4j. Whether `KnownStyles.xml` should take Word 365's form is
    docx4j's to decide first.
- **A difference left.** Word's cells were 4508 twips over a text width of 9026, where this package's share it equally
  (4513). One table of two columns doesn't give Word's rule, so it isn't guessed at.

**Finding 2, `headerRowCount`: measured by the round core-ts-header-rows (CR-038.0e), and fixed.** Phase 0b read
Word's `headerRowCount` as 1 on every table it met, none of them holding a `w:tblHeader`, each with its `tblLook`'s
`firstRow` on. This package counted the leading `w:tblHeader` rows. The round separates the two.
- **The set** (`test/touching-tables/build-header-rows.mjs`): 14 `check` jobs on 11 templates, one table of 4 rows
  each, no style.
  - th01 to th10 read: `firstRow` on or off in both forms, in `w:val` alone and in the attributes alone, and no
    `tblLook`; `w:tblHeader` on no rows, row 1, rows 1 and 2, and row 2 alone.
  - th11 reads a table naming no style in a package whose default table style is a custom one (finding 1's open case).
  - th12 to th14 set `headerRowCount` to 0 or 2.
  - Every job reads `headerRowCount`, `style`, `styleBuiltIn`, each row's `isHeader`, and the table's `w:tblStyle`,
    `w:tblLook` and each row's `w:tblHeader` from `getOoxml()`; Word saves each.
- **The run:** 22 December 2026, 12:58:09 to 13:04:27 AEDT, Word 16.0.20326.20440 (Windows), bridge `958f35f` (to-vm
  1061), between the controls chr-mu-control-a and b. All 16 opens were silent and every script answered. The writes
  reported done. Each job's report, Word's save and its trimmed `result.json` are in
  `test/touching-tables/results-header-rows/`, with a SHA-1 manifest; every input, script, page and `job.json` equals
  the staged set's, and every output its sha256.

| Job | `firstRow` | `w:tblHeader` rows | `headerRowCount` | `isHeader` |
|---|---|---|---|---|
| th01 | on, both forms | none | 1 | T F F F |
| th02 | off, both forms | none | 0 | F F F F |
| th03 | on | 1, 2 | 2 | T T F F |
| th04 | off | 1, 2 | 2 | T T F F |
| th05 | off | 1 | 1 | T F F F |
| th06 | on | 2 alone | 2 | T T F F |
| th07 | no `tblLook` | none | 1 | T F F F |
| th08 | on, `w:val` alone | none | 1 | T F F F |
| th09 | off, `w:val` alone | none | 0 | F F F F |
| th10 | on, attributes alone | none | 1 | T F F F |
| th11 | on, custom default style | none | 1 | T F F F |

- **Word's reading.** A row is a header row where it carries `w:tblHeader`, or where it is the table's first row and
  the table's look has its first row on. A table stating no `tblLook` reads as `04A0`, first row on (th07); the
  attributes and `w:val` are read as the resolver's `lookOf` reads them (th08 to th10). `headerRowCount` counts the
  leading header rows, so th06's row 2 counts after the look's row 1.
- **Word's writes.** Setting `headerRowCount` to 0 turned the look's first row off (`04A0` to `0480`, th12) and left no
  `w:tblHeader`. Setting it to 2 wrote `w:tblHeader` on rows 1 and 2, and turned the first row on where it was off
  (`0480` to `04A0`, th13) or left the look alone (th14). Word's saves agree.
- **Word's normalising**, not this package's: Word's `getOoxml()` and save write a `w:tblLook` in both forms, `04A0`
  where a table states none (th07 to th10).
- **Now.** `TableRow.isHeader` reads Word's rule, over a joined table's first row and the first part's look. Its setter,
  an extension (Office JS's is read-only), writes `w:tblHeader` alone. `Table.headerRowCount`'s setter writes
  `w:tblHeader` on the first rows and off the rest, and turns the first part's look's first row on or off as Word does,
  in both forms, where it doesn't already read so. A table style's own `w:tblLook` is not read here; unmeasured.
- Phase 0b's pins for these two reads are gone: its jobs now hold `headerRowCount` and `isHeader` to Word's.

**Tests** (`test/touching-tables.test.mjs`, 123): the pins for all three findings are gone, each round's reads now held
to Word's `style`, `headerRowCount` and `isHeader`; two tests hold findings 1 and 3's readings and the saved form
(`TableGrid` defined on save where the package lacks it); and each of the round's 14 jobs runs its own script through
the shim, held to Word's report: the tables' reads exactly, the XML's look as the flags it reads as, and th11's
`w:tblStyle` aside. The suite: 2,317 of 2,317 on Node 24 at 4 workers, and typecheck is clean (22 December 2026).

## 8. Sources

- docx4j CR-098, `docs/developer/change-requests/CR-098-touching-tables-joined-as-word-joins-them.md`: §1, §2.2 to
  §2.4 (the rule and its measurements), §4.3 (the hand-off and docx4j-markdown's fix).
- docx4j `68e8cd41b` (`MarkdownImporter`, `MarkdownToWmlVisitor`, `MarkdownImportExtensionsTest`).
- The bridge share's `bridge/portfolio/gold-w19-*` and `gold-w19b-*`: the inputs, Word's re-saves and PDFs.
