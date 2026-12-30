# Universal measures, table widths and cell margins (CR-035)

The main part of each probe of six Word rounds (`<job>.source.xml`) beside the main part of Word 365's save of it (`<job>.word365.xml`),
copied unedited from the objects package's `test/fixtures/cr025-probe/`, whose `SOURCE.md` says who built each round and how it ran.
Rounds cr089-j1, cr089-w1 and cr089-w2 are docx4j's, cr043-c, cr043-c2 and cr043-d1 docx4j-python's. Where a probe was run twice only the first
run is here; the two agreed. `manifest.json` has each part's SHA-256 and whether Word opened the probe: it refused two, `10MM` and `1e1mm`,
which so have no save. `universal-measures.test.mjs` reads them.
