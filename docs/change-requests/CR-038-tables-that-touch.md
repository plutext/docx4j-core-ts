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
- **Phase 1 is not started:** D1 needs its own design section first, a `Table` over several `w:tbl` elements (section 6).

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

## 6. Tests and phases

- **Section 3:** done (2026-12-13).
- **Phase 0:** done 2026-12-14 (section 4.1).
  - `test/touching-tables/build.mjs` writes the template and every script byte for byte.
  - `gold-w19/` holds docx4j's 36 inputs.
  - `results/` holds each job's report, Word's save and the trimmed `result.json`, under a SHA-1 manifest.
  - Phase 1's tests run each job's own script through the Word shim on the same input and hold it to Word's report,
    as `table-shading.test.mjs` does.
- **Phase 1:** D1 to D5 as decided (15 December 2026), each held to phase 0's results. D2 to D5 are about a day. D1, a `Table` over several `w:tbl` elements, needs its own section first, and is likely several days.

## 7. Sources

- docx4j CR-098, `docs/developer/change-requests/CR-098-touching-tables-joined-as-word-joins-them.md`: §1, §2.2 to
  §2.4 (the rule and its measurements), §4.3 (the hand-off and docx4j-markdown's fix).
- docx4j `68e8cd41b` (`MarkdownImporter`, `MarkdownToWmlVisitor`, `MarkdownImportExtensionsTest`).
- The bridge share's `bridge/portfolio/gold-w19-*` and `gold-w19b-*`: the inputs, Word's re-saves and PDFs.
