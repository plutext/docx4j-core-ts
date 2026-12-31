# Fields deleted in part (CR-002 section 79)

Complex fields with their begin, their end or part of their code tracked as deleted, in one paragraph and over several, with Word 365's save of
each after Accept All (`*.accepted.docx`) and after Reject All (`*.rejected.docx`). Copied unedited from four Word rounds of 2026-12-31
(Word 365 build 20326.20440, through the Word bridge); every file opened with no prompt.

- **`core-ts-field-spans/`**: this package's own, 26 files: what stands either side of the field, a table, a control and a section break inside it, a
  cell, a control and a text box round it, and a field whose ends are in different places (`b2`, `b3`, `b4`, `b6`). Three more shapes are not here: Word
  refuses to open a file whose field ends in a block control, a control in the line or a link that it did not begin in.
- **`cr043-mp1/`** and **`cr043-mf1/`**: docx4j's, six files each.
- **`wd116/`**: the portfolio's, five files, one paragraph each.

`SHA1SUMS` says what each file is. `partly-deleted-field.test.mjs` reads them.
