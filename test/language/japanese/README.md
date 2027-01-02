# Japanese dates in Word (CR-042 section 14.6)

The Word round `core-ts-japanese` (2 January 2027, Word 365 build 20326.20440, a Windows whose region is Australia): two documents made for it, each run twice with the same text, and each
opened with no prompt but the one for updating fields.

- **`p1-fields.docx`**: 251 `DOCPROPERTY` fields, each of a custom property that is a date, with a `\@` picture.
- **`p2-controls.docx`**: 259 date controls bound to a date, the same pictures in `w:dateFormat`.
- **`answers.tsv`**: what Word wrote in each: a file, a case, its kind and date, its language, the field or the picture, and Word's text. Read from the saved documents, both runs alike.
- **`SOURCES`**: the SHA-256 of each of Word's saves, which are in `~/claude-scratch-archive/core-ts/core-ts-japanese-results/`.

`SHA1SUMS` says what each file is. `japanese-dates.test.mjs` reads them.
