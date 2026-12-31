# An inserted last paragraph (CR-002 section 79.2)

This package's Word round core-ts-last-mark (2026-12-31, Word 365 build 20326.20440, through the Word bridge): 16 documents whose body, table cell,
content control or text box ends in a paragraph with its mark tracked as inserted, whole, empty, or with text that isn't tracked; and, as controls,
the same not last. Word's save of each after Accept All (`*.accepted.docx`) and after Reject All (`*.rejected.docx`), unedited; every file
opened with no prompt.

`SHA1SUMS` says what each file is. `last-paragraph.test.mjs` reads them.
