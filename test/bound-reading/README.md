# What the text model reads of a control bound to custom XML (CR-012 section 27)

Four sources, each file copied unedited; `SHA1SUMS` holds the digests. Apache-2.0. `bound-reading.test.mjs` reads them.

- `word365/`: eight of the portfolio's probes of 22 October and 2 November 2026 (`Office 2016/bind-fun/` on the share, its `README.txt`), each with
  Word 365's own save of it, `<name>-word365.docx`: what Word showed, since its save holds it. The other five, with theirs, are in `../store-items/`.
- `linked-place/`: docx4j's `docx4j-core-tests/src/test/resources/OpenDoPE/linked-place/`, the files of its `LinkedPlaceTest`: a control round a row, several cells,
  a table, a table and a paragraph, a cell holding a table, or other controls. They are inputs of docx4j-python's Word rounds cr049-w0, cr049-w2, cr049-d,
  cr049-e (`w15r-*`) and cr014-nc (`nested-*`), and of this package's core-ts-bound-kinds. `word-cr014-nc.tsv` is what Word did with each `nested-` file.
- `cr049-e/`: ten more inputs of docx4j-python's round cr049-e (its `tests/fixtures/binding-cr049-e/` at `42e9732`), a date, a list or a check box round more than
  one value's place among them, with its `word.tsv`, what Word did with each, `linked-place/`'s `w15r-*` included.
- `w15-linked-document.docx`: docx4j's, a rich-text control mapped by `w15:dataBinding` to a whole document, Flat OPC.
