# What Word does by a document's, a run's or a control's language (CR-042 section 9)

Sixteen documents of the Word round `core-ts-language` (2027-01-01, Word 365 build 20326.20440, a Windows whose region is Australia), made for it, copied
unedited, with Word's text save of four (`*-word365.txt`). Each was run twice with the same text, and Word opened each with no prompt but the one for
updating fields. `cases.tsv` says what each labelled line holds.

- **`w1-*.docx`**: the same ten lines under twelve `w:themeFontLang`s; `w1-fonts-word365.tsv` is the font Word's PDF draws the two Latin lines in.
- **`w2-controls.docx`**: date controls bound to 1 February 2027, 15:05, in 15 languages and six formats.
- **`w3-fields.docx`**: `CREATEDATE` of the same time in the same languages and pictures.
- **`w4-case.docx`**: a field's `\* Upper`, `Lower`, `Caps` and `FirstCap`, and `w:caps`, on runs in Turkish, Azeri, German, Greek, Dutch, Lithuanian and English.
- **`w5-en-us.docx`**: 42 numbers in words and as ordinals, in lists and fields.

The rest of the round, the other languages' number words, is in `~/claude-scratch-archive/core-ts/core-ts-language-results/`.
`SHA1SUMS` says what each file is. `language.test.mjs` reads them.
