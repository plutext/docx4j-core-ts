# docx4j-core-ts adapter for docx-platform-tests

The adapter of [`@docx4j/core-ts`](https://www.npmjs.com/package/@docx4j/core-ts) for
[open-agreements/docx-platform-tests](https://github.com/open-agreements/docx-platform-tests), adapter protocol version 1: one operation
on one document, as the suite's runner calls it. It is one script, `run-adapter.mjs`, which imports the package by name and nothing else
but Node's own modules. It isn't part of the published package.

In the suite it sits at `adapters/docx4j-core-ts/`, with `install.sh` to put a release from npm beside it, and `registry-fragment.json` as
its entry in `registry/adapters.json`. In this repository it runs against the build in `dist/`: `npm run build` first.

It needs 0.10.0 or later. In 0.9.0 the content API has no headers or footers, and the two operations on them end in an error.

## What is library API and what is glue

`@docx4j/core-ts` is a typed tree over the package and a content API in the shape of Office JS (`Body`, `Paragraph`, `Range`, `Table`,
`Comment`, `Section`). The adapter calls that API. Its own code reads the arguments, finds the target and declines what the API has no
operation for. What every operation shares:

- "The first paragraph containing the text" is the first hit of `body.search(text, { matchCase: true })`: the main document's paragraphs in
  order, those in tables and content controls too. A hit may cross runs. A `^` is doubled, since it starts one of Word's Find codes.
- `tableIndex` is `body.tables[i]`, the body's own tables, as Office JS lists them.
- `fontSizeHalfPoints` is halved: `Font.size` is in points.
- The output is `pkg.save()`, which writes back only the parts that were changed.

| Operation | `@docx4j/core-ts` |
|---|---|
| `acceptAllTrackedChanges`, `rejectAllTrackedChanges` | library: `pkg.acceptAllRevisions()` and `rejectAllRevisions()`, Word's Accept All and Reject All, over every story |
| `replaceFirstTextOccurrence` | library: the hit's `insertText(replaceText, 'Replace')`, in the first replaced character's formatting |
| `formatFirstTextOccurrence` | library: the hit's `font.bold`, `italic` and `size` |
| `addCommentOnFirstTextOccurrence` | library: `pkg.author`, then the hit's `insertComment(text)`, which makes the comment parts where there are none |
| `removeAllComments` | library: `delete()` on each of `body.getComments()`; the comment parts stay, empty. **Declined** where one is left, in a footnote say, which only the body's list would miss |
| `composeDocumentWithParagraphs` | library: `createPackage()`, `body.insertParagraph(text, 'End')`, and its `font` |
| `composeDocumentWithTable` | library: `body.insertTable(rows, columns, 'End', values)`. **Declined** for rows of different lengths |
| `composeDocumentWithHyperlink` | library: the new paragraph's `getRange('Content').hyperlink = url` |
| `composeDocumentWithHeaderText`, `setDefaultFooterText` | library: `(await pkg.getSections())[0]`, then `getHeader('Primary')` or `getFooter('Primary')`, and its `insertText(text, 'Replace')` |
| `composeDocumentWithNumberedList` | library: `startNewList()`, `attachToList(id, level)` and `setLevelNumbering(level, ...)`, or `setLevelBullet`. Glue: `numberFormat` mapped to Office JS's `Word.ListNumbering`. **Declined** for a format it has no name for |
| `composeDocumentWithCompatibilityMode` | library: `createPackage({ compatibilityMode })`. **Declined** for a mode Word doesn't have (it has 11, 12, 14 and 15) |
| `appendParagraphWithText` | library: `body.insertParagraph(text, 'End')`, and its `font` |
| `insertParagraphAfterAnchorText` | library: the hit's paragraph's `insertParagraph(text, 'After')`, which takes the anchor's paragraph properties, as in Word |
| `appendTableRow` | library: `table.addRows('End', 1, [cellTexts])`. **Declined** for more texts than the table has columns |
| `deleteTableRowAtIndex`, `setTableCellText` | library: `row.delete()`, `cell.value = text` |
| `applyParagraphStyleToAnchor` | library: `paragraph.styleId`. A style of Word's that the document lacks is added first (`pkg.styles.ensure`); any other is an error |
| `applyNumberingToAnchorParagraph` | library: `paragraph.attachToList(numberingInstanceId, level)` |
| `mergeTableCellsInRow` | **declined**: the content API doesn't merge cells |

A missing text, table, row or cell is an error (exit 1).

## Known failures

The two scenarios with an unknown, ignorable extension in a content control (`unrelatedTextEditPreservesOpaque...`) fail. An element inside
`w:sdtPr` and an attribute on `w:sdt` in a namespace the package doesn't know are reported when the document is read (`part.skipped`) and
aren't written back once the part has been changed. Microsoft Word doesn't write them back either. The namespace declaration and
`mc:Ignorable` are kept.

## Measuring it here

```
npm run build
node platform-tests-adapter/measure.mjs <a clone of docx-platform-tests> [--results out.json] [--adapter '["cmd", "arg"]']
```

`measure.mjs` is an evaluator of our own, written from the suite's `docs/scenario-dsl.md` (version 1.8). It reads the clone's scenarios as data and
runs nothing in it. `--adapter` measures another adapter. The suite's own runner stays the authority for a published result.

**Maintenance policy:** best-effort, by the docx4j project (Plutext). `install.sh` names a released version; a new release is measured by
changing it.
