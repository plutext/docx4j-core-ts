# Where a list level starts, and a count of 0 (CR-001 sections 30 and 31)

Three files of docx4j-python's Word round cr033-l (its CR-033 section 17.2; 2026-12-31, Word 365 build 20326.20440), copied
unedited with Word's text save of each (`*-word365.txt`). Each was run twice, with the same result.

- **`ask-start.docx`**: 50 or so lists, a level stating no `w:start`, one stating 0, and one stating 1, in five number formats, on
  two levels, with an override. Word opened it with no prompt.
- **`ask-absent-level.docx`**: a definition with its first level alone, its second and third used. No prompt.
- **`ask-start-no-val.docx`**: a `w:start` with no `w:val`. Word asks to repair it, and the repair puts its own default list in place
  of the whole numbering part.

Two of the portfolio's Word round wd116 (2026-12-31, the same build), with Word's text save of each. No prompt; each run twice, the same.

- **`zero-formats.docx`**: a list from 0 in each of 57 number formats and two custom ones, three items each.
- **`zero-inherited.docx`**: two levels, the first from 0 in each of the formats with no zero, with `w:isLgl` on the second and without.

One of docx4j's Word round cr043-tw1 (2027-01-01, the same build), with Word's text save of it. No prompt; run twice, the same.

- **`lg-own-formats.docx`**: a level carrying `w:isLgl` in each of 14 number formats, over a level in roman numerals and one in `decimalZero`; `w:isLgl` on a list of one level, on a third level, and
  without (CR-001 section 33).

`SHA1SUMS` says what each file is. `list-start.test.mjs` reads them.
