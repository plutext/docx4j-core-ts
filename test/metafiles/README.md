# docx4j's metafiles and its answers for them (CR-036 phase 3)

The oracle for `InspectImages.metafileText`, docx4j's reader of a WMF's or EMF's text records ported under CR-036 D13 (a)
(section 2.6.5). `metafiles.test.mjs` holds this package's reader to what docx4j answers, line for line.

## The metafiles

docx4j tracks 80 metafiles at `e0cf31e7d` (`VERSION_17_3_8`'s head, 1 December 2026; `git ls-files | grep -iE
'\.(emf|wmf)$'`): `docx4j-core-tests/src/test/resources/` `metafiles/` (33), `metafiles-1bit/` (29) and `anon/` (1),
`docx4j-export-fo-tests/src/test/resources/metafiles/` (8) and `docx4j-samples-docx4j/sample-docs/metafile-samples/` (9).
They are 62 distinct files; the copies in the other two modules and `anon/probe.emf` (which is `61294.emf`) are the same
bytes as one in `docx4j-core-tests`' `metafiles/`.

The 21 distinct ones that hold text by docx4j's answer, or that docx4j's decoder refuses, are copied here unedited, each
under its name in `docx4j-core-tests/src/test/resources/metafiles/`, all under 1 MB (508 KB in all). `manifest.json` gives
each one's SHA-1, docx4j's answer in brief and every docx4j path that holds it. They are Apache POI's: docx4j took them
from POI's `test-data/` (Apache License 2.0, docx4j's licence too), and its `metafiles/README.md` gives each one's POI
path. The fuzzer findings (`clusterfuzz-*`, `crash-*`), `61294.emf`, `61338.wmf` and `bug69924.wmf` are deliberately
malformed.

| | files | distinct | copied |
|---|---|---|---|
| text | 21 | 13 | 13 |
| refused | 10 | 8 | 8 |
| no text | 49 | 41 | 0 |

## docx4j's answers

`docx4j-answers.json` is what `InspectImages.metafileText` answers for each of the 80: its lines, or that it throws, with
the exception's class and message (docx4j's walk skips such a part as `unreadable`). Written by `test/java`'s
`MetafileHarness` (`test/java/README.md`, "The metafile harness") against docx4j 17.3.6 from Maven Central (tag
`docx4j-17.3.6`, `4afcf4be8`; the `docx4j-core` jar's SHA-256 begins `712f549dcbf57df8`, the jar every golden is cut
from) on JDK 21.0.12.1, 1 December 2026. 17.3.6's metafile parsing is `9296d18b0`'s, the reference: POI's copy has changed
since only in drawing.

`build.mjs` builds metafiles in memory, a few records around each rule: the object table, a SYMBOL font,
`ETO_GLYPH_INDEX`, the line rule, `META_EXTTEXTOUT`'s rectangle and pad byte, `EMR_EXTTEXTOUT`'s offsets, a record past
its size or the file's end, the end records, an unknown type, D13's difference and an unpaired surrogate; and for each
LOGFONT character set the WD's table names but SYMBOL, and one it doesn't (200), a `META_TEXTOUT` and an
`EMR_EXTTEXTOUTA` drawn in it, holding every byte from 0x80 to 0xFF before four trails and a lead byte at the end, so
that each code page meets its pairs of every shape (D11; `wmf-code-page-<n>`, `emf-code-page-<n>`): 74 cases.
`docx4j-built-answers.json` is the same harness's answer for those exact bytes, written out by `node
test/metafiles/build.mjs <directory>` (with no directory it writes nothing); the test holds each case's SHA-1 to it, so a
change to a case needs the harness run again.

## Where this reader and docx4j differ

On the 80, nowhere (all 80 read in place from docx4j's checkout on 1 December 2026; the test reads the 21 copied): every
file's lines are docx4j's, character for character, and the 10 docx4j refuses are refused here. In three of those the record POI refuses at is one this reader reads past by its size (D13 (a)), and the file is
refused further on: `clusterfuzz-testcase-minimized-6701721724125184.wmf` (a `META_DIBCREATEPATTERNBRUSH` brush style),
`...-5318384433823744.emf` (an `EMR_BITBLT`) and `...-6466833057382400.emf` (an `EMR_ALPHABLEND`). The test lists them
with both reasons.

Among the built cases, two, each listed and asserted: D13's difference, a record of another kind POI refuses inside, a
`META_DIBCREATEPATTERNBRUSH`'s brush style or an `EMR_POLYLINE16` whose count runs past its size, is read past here, so the
text after it is read (`wmf-dib-brush-style-67`, `emf-polyline-past-its-size`). An unpaired high surrogate in an
`EMR_EXTTEXTOUTW` (`emf-utf16-unpaired-surrogates`) is read as Java's UTF-16LE decoder reads it, with the unit after it as
one malformed sequence, since D11's decoder reads UTF-16LE as Java does; `TextDecoder` would replace the surrogate alone.
