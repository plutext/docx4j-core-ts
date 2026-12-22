# Word splitting a table in two: CR-038 D14's round

Jason, 22 December 2026: "order the VBA job". The editor is CR-038's main use (section 7.11): it should join two tables by
docx4j CR-098's rule R3 when the content between them is deleted, and it could offer a UI to split a table in two. A split
has to leave something between the two tables, or R3 joins them again when Word opens the file. Office JS has no split,
and nothing in core-ts or docx4j measures Word's (docx4j-76, 22 December 2026). So this round has Word 365 split tables
through its object model, as a trusted script (`table-split`, the bridge's `script` verb), as the editor's ED-017 rounds
did (`table-edge`, `table-edge-merge`). Round `core-ts-table-split`.

## What the round asks

1. What Word puts between the two tables: a paragraph, presumably. What its `w:pPr` and mark's `w:rPr` hold, and whether
   they come from the split row's first paragraph (row 3's paragraphs have their own alignment, a bold mark and a blue
   run; the others have only the style CellText).
2. What each half keeps: its `w:tblPr` (both whole?), its `w:tblGrid` (the full grid, or trimmed to the columns its rows
   use?), and whether the second half repeats a `w:tblHeader` row.
3. Where the rows below the split carry a `w:tblPrEx` (Word's own save of a joined table, phase 0's `tt-r-borders` and
   `tt-r-look`), whether it becomes the second table's `w:tblPr` or stays on its rows. Where Word merged two grids on
   saving a join (`tt-r-grid-shift`), whether each half gets its own back.
4. A split inside a vertical merge, a floating table's `w:tblpPr`, a table in a cell and one in a block content control.
5. Under Track Changes: what Word records, and what Accept All and Reject All leave. Reject All should leave the two
   tables touching, so Word reads them as one again; the round shows whether it does.
6. Whether `Selection.SplitTable` (the ribbon's Split Table) and `Table.Split` write the same.

## The input

The job brings these files by fixed name. All are purpose-built, with no corpus content.

- Built by `../build-split.mjs` (the same bytes on every build): `createPackage()`'s parts, with a table style SplitGrid
  (single borders; its first row bold on grey) and a paragraph style CellText (no space after, 10 pt). Each holds a
  paragraph "Above the table.", the table, and "Below the table.". Each table is 9026 twips wide, fixed, SplitGrid's,
  `w:tblLook` 04A0, its cells `R<row>C<column>` in CellText; row 3's paragraphs also centred, with a bold mark and a blue
  run.
  - `split-plain.docx`: 4 rows of 2 columns.
  - `split-header.docx`: 5 rows of 2 columns, row 1 a header row (`w:tblHeader`).
  - `split-grid.docx`: 3 columns (3000, 3000 and 3026 twips); rows 1 and 2 use all three, rows 3 and 4 only the first two
    (`w:gridAfter 1`, `w:wAfter 3026`).
  - `split-vmerge.docx`: 4 rows of 2 columns, column 1 merged down rows 2 and 3 (`w:vMerge`; the text M in row 2).
  - `split-float.docx`: `split-plain`'s table floating (`w:tblpPr`, anchored to the text, 200 twips down).
  - `split-nested.docx`: a one-row table (no style) whose first cell holds "O1", then `split-plain`'s table at 4300 twips
    (N), then an empty paragraph; its second cell holds "O2".
  - `split-sdt.docx`: `split-plain`'s table in a block-level content control (tag C51).
- Copied as they are:
  - `joined-borders.docx`: Word's save in CR-038 phase 0 (`results/tt-r-borders…word.docx`) of docx4j's probe of two
    touching tables that differ in borders. One `w:tbl` of 4 rows; rows 3 and 4 carry a `w:tblPrEx` with B's borders.
  - `joined-look.docx`: the same for `w:tblLook` (`results/tt-r-look…word.docx`); rows 3 and 4 carry B's look.
  - `joined-grid-shift.docx`: the same for two grids (`results/tt-r-grid-shift…word.docx`): one grid of 4400, 113 and
    4513 twips, which A's rows span as 4513 and 4513 and B's as 4400 and 4626.
  - `touching-same.docx`: docx4j's gold-w19 probe (copied under docx4j-76's leave of 10 December 2026): two touching
    `w:tbl` elements alike, 2 rows each, which Word reads as one table of 4 rows.

## The cases (`cases.tsv`, one `.docx` each)

Each case starts from a fresh copy of its input. T is `ActiveDocument.Tables(1)` (in `split-sdt`, the table in the
control); N is `ActiveDocument.Tables(1).Cell(1,1).Tables(1)`. The caret goes to the start of `Cell(row, 1)` of the table
in the row named, unless the case names a cell, and `Selection.SplitTable()` runs, the ribbon's Split Table. If it raises,
the script records the error and tries `Table.Split(row)`, recording which ran. Each case runs with Track Changes off
(`-off`), and the two marked "on" again with it on (`TrackRevisions`, `-on`).

| Case | Input | Table | Split before | Call | Tracking |
|---|---|---|---|---|---|
| s01 | `split-plain` | T | row 3 | `Selection.SplitTable` | off, on |
| s02 | `split-plain` | T | row 3 | `T.Split(3)` | off |
| s03 | `split-plain` | T | row 1 | `Selection.SplitTable` | off |
| s04 | `split-plain` | T | row 4, the last | `Selection.SplitTable` | off |
| s05 | `split-header` | T | row 3 | `Selection.SplitTable` | off |
| s06 | `split-grid` | T | row 3 | `Selection.SplitTable` | off |
| s07 | `split-vmerge` | T | row 3, inside the merge; the caret in `Cell(3,2)` | `Selection.SplitTable` | off |
| s08 | `split-float` | T | row 3 | `Selection.SplitTable` | off |
| s09 | `split-nested` | N | row 3 | `Selection.SplitTable` | off |
| s10 | `split-sdt` | T | row 3 | `Selection.SplitTable` | off |
| s11 | `joined-borders` | T | row 3, B's first | `Selection.SplitTable` | off, on |
| s12 | `joined-look` | T | row 3, B's first | `Selection.SplitTable` | off |
| s13 | `joined-grid-shift` | T | row 3, B's first | `Selection.SplitTable` | off |
| s14 | `touching-same` | T | row 3, the second `w:tbl`'s first | `Selection.SplitTable` | off |
| s15 | `touching-same` | T | row 2, inside the first `w:tbl` | `Selection.SplitTable` | off |

Then, for `s01-on.docx` and `s11-on.docx`:

- open the save, `ActiveDocument.Revisions.AcceptAll()`, and save it as `<name>-accepted.docx`;
- open the save again, `ActiveDocument.Revisions.RejectAll()`, and save it as `<name>-rejected.docx`.

That is 17 splits and 4 resolutions: 21 files.

## What each row of `cases.tsv` records

One row for each file, tab-separated, as `table-edge`'s: `case`, `file`, `input`, `call` (the one that ran), `error`
(empty if none), and:

- `tables`: the container's table count before and after (`ActiveDocument.Tables.Count`; for s09,
  `ActiveDocument.Tables(1).Cell(1,1).Tables.Count`), as `1 -> 2`;
- `rows`: each table's `Rows.Count` after, in order, as `2+2`, where the object model gives it;
- `between`: the text from the end of the first half's range to the start of the second's, a paragraph mark shown as ¶;
- `style`: the style name of the first paragraph there;
- `reopened`: the container's table count when the saved file is opened again;
- `note`: anything else the script saw, and the self-checks' notes.

A resolution's row has `call` AcceptAll or RejectAll, and its `tables` and `reopened` the same way. `word.json` records
`Application.Build` and `Application.Version`.

## How the script works

As `table-edge-merge`'s:
- It works in a local temp folder and copies the results to `<Dir>\table-split`.
- It never sets an application option.
- Each document gets `RemovePersonalInformation = True` before its save.
- It leaves Normal.dotm alone and keeps its saves out of Word's recent files.
- It puts `AppWindowPos` back if Word moves it.

Saves are `.docx` (`wdFormatXMLDocument`), in the compatibility mode the document opened in.

**Self-checks** (exit 2, keeping what it made):
- every save is a zip whose `word/document.xml` parses;
- each `-off` save holds no `w:ins` or `w:del` and no `w:trackRevisions`, and each `-on` save holds `w:trackRevisions`;
- Word exited.

Reported in the note column, not failed: an `-on` save with no revision, and an `-accepted` or `-rejected` save that
still holds `w:ins` or `w:del`. A missing input exits 3 before Word starts.

**Added by the portfolio when it relayed this spec to the VM** (to-vm 1051, 22 December 2026), and agreed here:
- Where both `Selection.SplitTable` and `Table.Split` raise (s07, s09 and s10 may), the row records both errors, the
  document is saved unsplit, and the script carries on.
- The object model refuses `Rows(i)` in a table with vertically merged cells (error 5991, met in the editor's
  `table-edge-merge`), so s07 finds its row through `Cell(r, c)`.
- s03's split before row 1 may leave `tables` at `1 -> 1`, a paragraph put above the table. That is an answer, not a
  failure.

## The results

Word's saves, `cases.tsv` and `word.json` go in `../results-split/` with a SHA-1 manifest, and CR-038 section 7.11 records
the answers.
