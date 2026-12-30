# Where a list level starts (CR-001 section 30)

Three files of docx4j-python's Word round cr033-l (its CR-033 section 17.2; 2026-12-31, Word 365 build 20326.20440), copied
unedited with Word's text save of each (`*-word365.txt`). Each was run twice, with the same result.

- **`ask-start.docx`**: 50 or so lists, a level stating no `w:start`, one stating 0, and one stating 1, in five number formats, on
  two levels, with an override. Word opened it with no prompt.
- **`ask-absent-level.docx`**: a definition with its first level alone, its second and third used. No prompt.
- **`ask-start-no-val.docx`**: a `w:start` with no `w:val`. Word asks to repair it, and the repair puts its own default list in place
  of the whole numbering part.

`SHA1SUMS` says what each file is. `list-start.test.mjs` reads them.
