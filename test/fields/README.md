# Fields computed (`fields: update`, CR-012 phase 5a)

What `test/fields.test.mjs` holds the text model's computed fields to. `SHA1SUMS` says what each file is.

- **`probes/`**: docx4j's field probes, copied unedited from `docx4j-core-tests/src/test/resources/fields/` at docx4j `4f78b9c15`
  (Apache-2.0), with what Word 365 showed for them: Word's text saves (`*-word365.txt`), the results typed from Word's screen
  (`cr067-phase1/results.txt`), and each field's result under a Windows regional format (`cr089-at/word-*.txt`; its `README.txt`
  says which is which). The expression probe and Word's save of it are in `../fixtures/fields/`.
- **`instructions.tsv`**: 3,000 field codes, made at random (formulas, comparisons, pictures, switches, references, properties,
  symbols and dates, well formed and not), each with docx4j's answer in a document whose decimal symbol is `.` and in one whose
  decimal symbol is `,`. `␀` is no answer: the field keeps its stored result. `symbols-point.docx` and `symbols-comma.docx` are the
  two documents (`build.mjs` writes them); the bookmarks are in `java/FieldCases.java`. Left out of the 60,000 cases it was drawn
  from: a number format (`\* Roman`, `\* ARABIC`) of a value that is no number, where docx4j writes `1`; a formula that comes to infinity;
  and one of 19 digits, whose last three differ.
- **`readings.tsv`**: docx4j's text model under `fields: update` on every document under `test/` that is committed, or is a probe
  here, and holds a field it computes: 99 documents, the three views, each block that holds a field with its text and its fields.
- **`no-end/`**: Word's round `core-ts-field-no-end` (2026-12-30, Word 365 build 20326.20440): 16 files of fields with no end and field
  characters alone, each with Word's text save (`*-word365.txt`) and its own save (`*-word365.docx`). Written by this package's session;
  each was run twice, opened silently, and gave the same both times (CR-012 section 36.9).

- **`case-switches/`**: Word's round `core-ts-numfmt-2` (2027-01-01, the same build): 231 fields with `\* Caps` or `\* FirstCap`, `cases.tsv` saying what each is, with Word's
  text save after it updated them (CR-012 section 38). Written by this package's session; run twice, the same both times. And docx4j's round `caps-w1` (the same day and build), copied
  unedited from its session: 252 fields, `caps-w1.tsv`, with Word's own save: `\* Caps` beside apostrophes and quotation marks, two and three `\*` switches, number formats and date pictures
  among them (CR-042 section 12).

- **`hash-w1/`**: docx4j's Word round `hash-w1` (2 January 2027, the same build), copied unedited from its session: a `\#` picture on 37 texts and five kinds of property, 599 fields, `word.tsv` saying what each is
  and what Word wrote (CR-042 section 14.7).

`instructions.tsv` and `readings.tsv` were made against docx4j `4f78b9c15` in UTC and en-US, docx4j-core on the class path:

    javac -cp <docx4j> -d <classes> java/*.java
    java -Duser.timezone=UTC -Duser.language=en -Duser.country=US -cp <classes>:<docx4j> FieldCases java/instructions.txt . instructions.tsv
    java -Duser.timezone=UTC -Duser.language=en -Duser.country=US -cp <classes>:<docx4j> FieldReadings readings.tsv .. <list of documents, relative to test/>
