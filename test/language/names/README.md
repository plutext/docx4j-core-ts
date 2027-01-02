# Word's month and day names, its capitals and small letters, and its numbers in a format (CR-042 sections 13 and 14)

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

## The second round

The Word rounds `core-ts-names-2` (80 documents) and `core-ts-names-3` (one), on 2 January 2027 with the same Word and Windows, all opened as silently. The 72 documents of names were run once,
a field and a control of every case; the other nine twice, both alike.

- **`names-2.tsv`**: `names.tsv`'s form for the other 456 cultures of Windows and 75 bare, old or made-up tags. Languages with the same names share a row, apart by spaces. 236 of them are in English because Word doesn't
  recognise the region, and its user edits in English.
- **`windows.tsv`**: Windows' own names (read from a Windows 10 on 1 January 2027, section 10.1) for the regions Word doesn't recognise, and for `hr-HR`, `hr-BA` and `ps-AF`, whose names in Word are corrected here
  (section 13.6). Languages, months, months beside their day, short months, days from Sunday, short days.
- **Seven documents** and **`answers-2.tsv`**, in `answers.tsv`'s form:
  - `c1-letters.docx`, `c2-letters-shown.docx`: every letter of Unicode 15.0 that has another case, in a field and under `w:caps`;
  - `f1-french.docx`: accented letters in France's French and Greece's Greek;
  - `d1-digits.docx`: `\* Caps` and `\* FirstCap` beside digits, apostrophes and at a text's end;
  - `e1-first-fields.docx`, `e1-first-controls.docx`: which pictures have `1er`;
  - `k1-punctuation.docx`: the commas and hyphens of a date, and texts of several numbers in a format;
  - and the rows `l1-tags` and `l2-tags-shown`, whose documents aren't here: the same letters in 649 tags, a row an answer, with every tag that has it.
- **`SOURCES-2`**: as `SOURCES`, for `core-ts-names-2-results/` and `core-ts-names-3-results/`, and `core-ts-names-2-staged/extract.py`.

`SHA1SUMS` says what each file is. `word-names.test.mjs` reads them.
