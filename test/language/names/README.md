# Word's month and day names, its capitals of accented letters, and its numbers in a format (CR-042 section 13)

The Word round `core-ts-names` (1 January 2027, Word 365 build 20326.20440, a Windows whose region is Australia): 30 documents made for it, each run twice with
the same text, and each opened with no prompt but the one for updating fields.

- **`names.tsv`**: what Word wrote for twelve dates of 2027 (4 January, 2 February, 3 March, 1 April, 7 May, 5 June, 4 July, 2 August, 7 September, 6 October, 4 November
  and 3 December) in six pictures and 118 languages. A row is a language, `field`, `control` or `both`, a picture, and the twelve texts.
  `scripts/generate-word-date-names.mjs` makes the package's table from it.
- **Six documents as Word was given them**, and **`answers.tsv`**, what Word wrote in each: a file, a case, its kind, its language, its content, and Word's text.
  - `o1-pictures-fields.docx`, `o1-pictures-controls.docx`: a month with and without its day, in 14 languages and 20 pictures;
  - `g1-capitals.docx`: `\* Upper`, `Lower`, `Caps` and `FirstCap`, `w:caps` and `w:smallCaps`, on accented letters in 24 languages;
  - `n1-words.docx`, `n2-numerals.docx`: 60 numbers and 11 texts in each of the eleven number formats;
  - `s1-switches.docx`: a `\#` picture on either side of a `\*`, and words in capitals with an apostrophe.
- **`SOURCES`**: the SHA-256 of each of Word's saves these were read from, which are in `~/claude-scratch-archive/core-ts/core-ts-names-results/` with the script that read them
  (`core-ts-names-staged/extract.py`). They were read from the saved documents, since Word's text save writes a curly quotation mark as a straight one; but what
  `w:caps` and `w:smallCaps` draw is only in the text save.

`SHA1SUMS` says what each file is. `word-names.test.mjs` reads them.
