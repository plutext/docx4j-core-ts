# Japanese dates in Word (CR-042 section 14.6)

The Word round `core-ts-japanese` (2 January 2027, Word 365 build 20326.20440, a Windows whose region is Australia): two documents made for it, each run twice with the same text, and each
opened with no prompt but the one for updating fields.

- **`p1-fields.docx`**: 251 `DOCPROPERTY` fields, each of a custom property that is a date, with a `\@` picture.
- **`p2-controls.docx`**: 259 date controls bound to a date, the same pictures in `w:dateFormat`.
- **`answers.tsv`**: what Word wrote in each: a file, a case, its kind and date, its language, the field or the picture, and Word's text. Read from the saved documents, both runs alike.
- **`SOURCES`**: the SHA-256 of each of Word's saves, which are in `~/claude-scratch-archive/core-ts/core-ts-japanese-results/`.

The round `core-ts-japanese-2` (the same day, build and computer; section 14.7), what the first left open: 788 cases.

- **`q1-fields.docx`**: properties at several times of day and of several types, the built-in dates, afternoons, an era's first year, other letters and languages, dates before 1900, and `QUOTE "..."` of sums with a number format.
- **`q2-fields-de.docx`**: dates with no picture in a German document. **`q3-controls.docx`**: the same pictures in date controls. **`q4-fields-odd.docx`**: a date with no zone, and a `vt:date`.
- **`answers-2.tsv`**: as `answers.tsv`. `␀` is an answer that differed between the two runs, seven cases of `g` and `G`: characters from Word's memory.

`SHA1SUMS` says what each file is. `japanese-dates.test.mjs` reads them.
