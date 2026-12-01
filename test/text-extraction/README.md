# The text extraction conformance suite (CR-012 phase 0)

What the text model (CR-012) is held to: the text extraction specification's conformance suite
(D8 a) and its agreement test (D8 b), copied from docx4j, which cut them (its CR-046, CR-050 and
CR-053). The specification is the portfolio's `docs/text_extraction_specification_wd.md`; its
`[PROBE]` reference names the docx4j commits the suite is normative at.

| Path | What |
|---|---|
| `suite/` | docx4j's `docx4j-core-tests/src/test/resources/text-extraction/`, whole and unedited: the fixtures (`phase0/*.docx`, `*.docm`), the tables (`expected-tokens.tsv`, `expected-findings.tsv`, `expected-order.tsv`, `case-statements.tsv`, `goldens.tsv`, `expected-inspection*.tsv`), the goldens (`phase0/*.txt`, `*.md`), the contracts (`GOLDENS.md`, `INSPECTION.md`), the probes' Word evidence and the builder's support files. Its own READMEs describe it. |
| `revisions/` | The CR-043 fixtures of docx4j's `revisions/` that `test/fixtures/` does not already hold (44 of 174), at their paths there. |
| `understood-namespaces.txt` | docx4j's published understood set (`docx4j-core/src/main/resources/org/docx4j/jaxb/`, REQ-306): since docx4j 17.3.6 the 114 Word was measured to understand, `UNDERSTOOD_NAMESPACES` in order. |
| `traversal-namespaces.txt` | docx4j's traversal set beside it, the 118 the understood file held before 17.3.6: what docx4j's readers traverse, deciding nothing (`TRAVERSAL_NAMESPACES`). |
| `manifest.json` | The docx4j commit, and for every file docx4j's path, its SHA-1 and its path here. The 130 revisions fixtures this repository already held are listed at their `test/fixtures/` paths. |
| `conformance.mjs` | The runner: docx4j's `ExtractionConformance`, mirrored. |
| `agreement.mjs` | The agreement test's runner: docx4j's `ViewAgreementTest`, mirrored. |
| `adapter.mjs` | The engine over this package's text model (CR-012 phases 2 and 3): docx4j's `TextsAdapter`, mirrored, advertising the statements this package implements (`IMPLEMENTED`), writing plain text or, for format `md`, Markdown (`MarkdownExporter`), and the agreement test's engine. |

`test/text-extraction.test.mjs` checks every file against the manifest, the protocol (the
runner's own tests, as docx4j's `ExtractionConformanceTest` has them), the suite with no engine
(every row pending, with its phase) and with the text model (every row it claims passing, the others
pending for a statement it doesn't claim; CR-012 sections 15.3 and 16.3), the whole-document goldens,
plain text and Markdown, as far as phases 2 and 3 can hold them, the agreement test over its fixtures,
and the understood set against docx4j's list.

The suite lives here rather than under `test/fixtures/`: the weekly parity workflow's
`RevisionsHarness` writes a golden for every `.docx` with revision markup at any depth under
`test/fixtures/`, and these files are held to the suite, not to that harness.

## Provenance

Copied 2026-12-01 from docx4j `4a59d6fe9` (`VERSION_17_3_8`, unreleased; CR-036 section 5.6), 428 files. Against
`9296d18b0` it changes only `INSPECTION.md` and `support/inspect_oracle.py`: docx4j CR-050 phase 7's four changes to
D18's font tests (`d0566e30b`, `13d12be39`: Arabic yeh, kaf and teh marbuta folded as a Persian face draws them, East
Asian text tested in the `w:eastAsia` face, U+F020 no blank, an Arabic letter's width not tested), and the
`image.metafile_text` row naming the three 8-bit records a SYMBOL-charset font leaves out (`4a59d6fe9`). The expected
tables are unchanged: the oracle gives the same 245 findings.

Copied 2026-12-01 from docx4j `9296d18b0` (`VERSION_17_3_8`, unreleased; CR-036 section 5.4), 428 files. Against the
17.3.7 release it changes only `INSPECTION.md`, whose new "Properties" section reads a run's, a mark's and a paragraph's
properties as the `PropertyResolver` does, with a cell's table context (docx4j CR-050 phase 6, `99112e16c`), and
`support/inspect_oracle.py` with it; the expected tables are unchanged.

Copied 2026-11-30 from the docx4j 17.3.7 release (`6bd641973`, tag `docx4j-17.3.7`, 2026-11-28; CR-036 phase 0): 428
files. Since 17.3.5 the suite gained:
- appendix cases 83 to 85 (`phase0/extraction-probe-opaque.docx`: two embedded PDFs and a picture whose only text is
  drawn; 85 cases, 33 additions), with their tokens, findings and inspection rows;
- in the inspection table, the new fixture's three rows and its status row, and case 63's two rows at its Fallback,
  now the branch not selected (docx4j `824565363`: `wpi` is understood);
- `phase0/goldens.tsv`'s second set, scenario `html reader present`, and its four `*.html-reader.*` goldens;
- three directories with tables of their own, which docx4j's `BrokenPartTest`, `PartNotReadTest` and `CompactProbeTest`
  read:
  - `broken-part/`, one document with one part broken in one way per file, and Word's saves (the docx-tool-identifier's
    brief);
  - `part-not-read/`, WD REQ-801's `part.not_read` fixture: styles, numbering and settings parts not well formed or
    absent;
  - `compact/`, the compact identification probe (the docx-tool-identifier's).

  Here the runner reads `broken-part/`'s and `compact/`'s tables, `test/part-not-read.test.mjs` reads
  `part-not-read/`'s, and the agreement test reads every file.

`understood-namespaces.txt` is now docx4j's 114 and `traversal-namespaces.txt` its 118, both equal to this package's
sets. `revisions/` is unchanged. The runner takes `ExtractionConformance`'s `default_language` scenario, and the
agreement runner takes `ViewAgreementTest`'s five refused files. Eight files have a styles or numbering part that
cannot be read. The content API refuses them, so at first the agreement runner reported them as `refused`, pinned by
name. Since CR-012 section 31 resolve-all reads them, as docx4j's does, and they are compared like the rest.
`part-not-read/` is read by `test/part-not-read.test.mjs`, a port of docx4j's `PartNotReadTest`. `phase0/`'s 1,812 rows and `dpp/`'s 192 are docx4j's, in its order (its report at `e10905fda`, whose
suite is the tag's).

The copy before (2026-11-03) was at the docx4j 17.3.5 release (`64fae4cd0`, tag `docx4j-17.3.5`, on Maven Central since 2026-11-01;
CR-012 section 24.7, its D1): 307 files. Since `198d015a3` the suite gained `dpp/` (docx4j CR-069's: Word's probe, its
bisected cases and `caps-lang` probes, Word 365's text saves of them in `word-saves.tsv`, its tables and two hand-cut
goldens), `bind-props.docx`, and appendix cases 68 to 82 (`extraction-probe-inspect.docx`, CR-050 phase 3 and CR-066
phase 4: 82 cases, 30 additions). The inspection table folds the reader-present rows in under a `capability` column
(CR-050 phase 4), and `expected-inspection-html-status.tsv` is gone. `expected-findings.tsv`'s `altchunk.not_expanded`
rows are keyed by the chunk's part name (CR-070, WD 0.47; CR-012 section 22.2 (a)). `revisions/` gained CR-068's
`cr068/`, CR-043 section 17's `s17/`, and this package's checks 54 and 57 saved by Word (`core-ts/`). Five fixtures the
first copies held here (`python/artefact8/`, the editor's `review/`) are now listed at their `test/fixtures/` copies.
The runner and the adapter take docx4j's changes to `ExtractionConformance` and `TextsAdapter`. `phase0/`'s rows are
docx4j's, in its order (1,772; docx4j's report at its head has 40 more, cases 83 to 85 of `02f9fc333`, after the
release), and so are `dpp/`'s 192.

The copy before that (`979aca7`, 2026-10-21) was at docx4j `198d015a3` (`VERSION_17_3_4`, CR-053 under WD 0.28, Word's rounds 11 and
12; committed 2026-10-21 and not yet pushed). Its suite is the one WD 0.28 (portfolio `f2046e5`) cites
at `4a8833eea`, with only `support/inspect_oracle.py`'s decoder changed. `4a8833eea` added a fifth
fixture, `extraction-probe-html.docx`, read only by an inspector with an HTML reader, with its tables
`expected-inspection-html.tsv` and `expected-inspection-html-status.tsv`. `d18693760`, just before,
added four CR-043 fixtures under `revisions/` (`python/artefact8/`, and the editor's
`review-for-word-word365-rejected.docx`).

The first copy (`77c5e1e`) was at `1d108c0af`, CR-053 phase 2, which WD 0.27 cited.

## Copying again

```
node scripts/copy-text-extraction-suite.mjs ../docx4j <commit>
```

It reads the commit with `git archive`, never the working tree, replaces `suite/` and `revisions/`
whole, and rewrites `manifest.json`. Review the difference before committing it, as `GOLDENS.md`
asks of a recut: a changed golden or table changes what the text model is held to. Then port any
change to docx4j's `ExtractionConformance` or `ViewAgreementTest` into the two runners, recount
the pending rows in `text-extraction.test.mjs`, and compare the runner's rows with docx4j's own
report (`docx4j-core-tests/target/text-extraction/conformance.tsv` and `dpp.tsv`): the same rows,
in the same order. Nothing here is edited by hand; a fault in the suite goes to docx4j.
