# Bound content controls round a cell, a row, several cells and a table (CR-002 section 73)

Three directories copied unedited from docx4j-python at `e87f934` (its `tests/fixtures/binding-cr049`, `-w1` and `-w2`), each
with its own README and `SHA1SUMS`: the inputs of its Word 365 rounds cr049-w0, cr049-w1 and cr049-w2, and `word.tsv`, what Word
did with each: whether it opened the file silently or repaired it, and what its own save shows. `bound-cells.test.mjs` holds this
package to them. Apache-2.0.

`marks/` is from docx4j-python's round cr049-e (Word 365, 2026-12-30), run a: its inputs `new-mark-inside`, `new-mark-out`, `new-mark-round` and `new-mark-comment`, a
bookmark or a comment in a plain-text control's stale text, and Word's save of each, copied unedited and named without `new-`, with `SHA1SUMS` (CR-002 section 77).

`kinds/` is this package's own round, core-ts-bound-kinds (Word 365, 2026-12-30): what `build-kinds.mjs` writes and Word's save of
each, copied unedited, with a SHA-1 manifest that says which Word opened silently and which it repaired.
