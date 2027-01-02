# @docx4j/core-ts

docx4j-core for TypeScript: Open Packaging (docx, pptx and xlsx as zip, and the flat OPC packages
that Office JS `getOoxml()` returns), typed parts and relationships, and docx4j's style, numbering
and font resolution, over the Office Open XML object model of
[`@docx4j/generated-objects-ts`](https://github.com/plutext/docx4j-generated-objects-ts). Node,
browsers and Word add-ins.

Status: [CR-001](docs/change-requests/CR-001-engine.md), the engine, is **complete**. The Open
Packaging layer, the typed parts and the packages (Phase A); `PropertyResolver`, list numbering,
so a paragraph can be asked for the label Word would paint, and font selection, so a run's font
resolves through the theme, with paragraph and run reads reporting the formatting that actually
applies (Phase B); the pptx and xlsx packages with `createPackage()`, the unzipped-directory
container, `clone()`, and the guides and examples below (Phase C). Every resolution answer is
held to docx4j's own on 45 documents (`test/golden/`, made by the Java harness in `test/java/`):
the resolver, the emulator and the selector agree with docx4j `VERSION_17_1_1` exactly.

```
npm install @docx4j/core-ts
npm install xpath        # optional, Node only: XPath over custom XML parts (browsers use document.evaluate)
```

```ts
import { WordprocessingMLPackage, ImagePart, ContentTypes } from '@docx4j/core-ts';

// a zip (Uint8Array), a flat OPC string from Office JS getOoxml(), or a PartStore
const pkg = await WordprocessingMLPackage.load(bytes);
const body = await pkg.getBody();                   // Office JS Word.Body, over the typed tree
body.insertParagraph('Hello World', 'End');
for (const range of body.search('draft', { matchWholeWord: true })) range.insertText('final', 'Replace');
body.paragraphs[0].font.bold = true;

const main = pkg.getMainDocumentPart();
const document = main.contents;                     // org_docx4j_wml.Document: the tree behind the views
const styles = await main.styleDefinitionsPart.getContents();

const image = new ImagePart('/word/media/image1.png', ContentTypes.IMAGE_PNG);
image.setBytes(pngBytes);
const rel = main.addTargetPart(image);              // rel.id is the r:embed to use in the document

const docx = await pkg.save();                      // zip: only the parts you unmarshalled are re-marshalled
const ooxml = await pkg.saveFlatOpc();              // pkg:package, for insertOoxml()
```

A part that is never touched is written back byte for byte; `getContents()` (or a view over
it) marks a part for re-marshalling. `mc:AlternateContent` is kept with every branch, as docx4j
keeps it: the content API reads the branch Word would (the first `mc:Choice` whose namespaces are
understood, else the `mc:Fallback`) at every level, and a save writes them all (`{ mcePreprocess: true }`
resolves the element when a part is unmarshalled instead, as Word does on open). Among a paragraph's runs
the branch read is edited in place and the others kept (CR-012 section 12). At block, row and cell level a
view in a branch is read-only (`NotSupportedError`), while resolving tracked changes, `replaceText`, a
tracked deletion, the column edits and the binding passes reach every branch (CR-013). Subpaths
`@docx4j/core-ts/opc`, `/parts`, `/packages` and `/model` give the layers separately,
`/office-js` the `Word` shim (below), `/html` HTML to WordprocessingML (a converter to an
intermediate form and a builder from it, CR-005 section 8; the HTML parser is yours, a browser's
`DOMParser` by default), and `/node` the one Node-only piece (the unzipped-directory
container; nothing else in the package imports a `node:` builtin, so a browser or add-in bundle
never sees one).

### Repairs

Some packages Word opens only after its repair prompt, and some it won't open at all. `LoadOptions.repair`
(WD REQ-207, [CR-031](docs/change-requests/CR-031-the-repair-option.md)) says how a load treats them:

```ts
const pkg = await WordprocessingMLPackage.load(bytes, { repair: 'word' });
pkg.repaired;                                       // 'none', 'word' or 'own'; a text result's metadata.repaired says the same
```

| The package | `refuse`, the default | `word` | `all` |
|---|---|---|---|
| Two zip entries of one name (OPC part names, without case) | `DuplicateEntryException` | The first of each read, as Word does: `package.duplicate_entry` | As `word` |
| More than one `officeDocument` relationship | `MultipleMainPartsException` | The last one's target read, as a fresh Word does: `package.multiple_main_parts` | As `word` |
| A relationships part in another namespace, or in none | `RelationshipsNamespaceException` | Every relationship read by its local name, as Word does: `package.relationships_namespace` | As `word` |
| An `External` `officeDocument` relationship beside an internal one | `ExternalMainPartException` | Refused: Word refuses it even through its repair | This package's own repair: the internal part read, every `External` main relationship dropped, its URL never fetched: `package.external_main_part` |
| An `External` `officeDocument` relationship alone | Refused: no main document part (REQ-321) | Refused | Refused |
| A relationships part that isn't well formed ([CR-032](docs/change-requests/CR-032-a-relationships-part-not-well-formed.md)) | Read at every value as Word's repair reads it: the relationships before the break, a part only a lost one named absent: `part.not_read`, the count kept. A save is refused (below) | Read the same; a save writes that repaired form | As `word` |
| `_rels/.rels` that isn't well formed, the main part's relationship lost with the break | `PartUnmarshalException`, naming the part and the parse error | Refused | Refused |
| A DOCTYPE in `[Content_Types].xml` or `_rels/.rels`, which ECMA-376 Part 2 forbids ([CR-033](docs/change-requests/CR-033-doctype.md)) | `DoctypeException` (`package.doctype`), naming the part | Refused, as Word refuses it after its repair prompt | Refused |
| A DOCTYPE in a part's relationships part, the core properties or a signature part | `DoctypeException` | Read as Word repairs it: the relationships part's relationships all lost (`part.not_read`, none kept), the core properties absent, a signature part read: `xml.doctype` | As `word` |
| A binary part a relationship names and the container lacks: a thumbnail, an image (`Target="NULL"` too), an OLE binary, an altChunk, a relationship of a type no standard defines ([CR-037](docs/change-requests/CR-037-a-part-the-package-does-not-hold.md)) | Read at every value as Word reads it, silently: the part absent (`BinaryPart.absent`; its bytes a `PartContentMissingException`; a picture of it has no image), `package.missing_part`. A save leaves the part out and writes its relationship, and any `Override`, as the package had them (`pkg.lastSave.absent`) | As `refuse` | As `refuse` |
| An XML part a relationship names and the container lacks (a header, notes, styles: the relationship's type decides, `XML_PART_RELATIONSHIP_TYPES`) | Refused, "cannot find part" | Refused, for now: CR-037 D2's own section is owed | Refused |
| A content control linked to one value, round more than one value's place: a table row, several cells, a table of several, a table and a paragraph, a cell holding a table, other controls ([CR-012](docs/change-requests/CR-012-text-model.md) section 27.4) | Read as stored: the text model's `sdt.binding_differs` | The **text model** reads what Word's repair leaves: the value in one cell or paragraph, the rest gone. `applyBindings` and a save still leave the control as it is | As `refuse`: that repair deletes text |

Each warning is on `pkg.warnings` and, in the text model, a warning of the same code. For a linked control only what
`Texts` and `Inspect` read changes, so a file read at `word` and saved here still has the control Word would repair. For the others a save then writes the
repaired package: one entry of each name, one main relationship, the right namespace, no `External` main
relationship. `repair` doesn't open the save's own gate ([CR-025](docs/change-requests/CR-025-dropped-content-reported.md)):
a changed part is written without what Word's own save drops too, such as an ignorable element Word doesn't understand,
each listed on `pkg.lastSave.dropped`; one that would lose anything else Word keeps, or won't open, needs
`pkg.checkLossOnSave = false`, each item then on `pkg.lastSave.lost`. Each `part.skipped` warning says which (`onSave`). The other shapes
Word repairs, such as an undeclared `mc:Ignorable` prefix or an element the model has no place for, read the same at
every value (CR-031 section 2.1.1).

A DOCTYPE anywhere else (the main part, a header, styles, a custom XML store, ...) is allowed by the standard, and is
read at every value: this package reads it itself, never the platform's parser, expanding its internal entities and
applying its attribute defaults within limits (nesting 8 deep, 10,000 references, 1 MiB of replacement text a part; past
one, the part reads as XML not well formed) and fetching nothing outside the package ([CR-033](docs/change-requests/CR-033-doctype.md)).
An `xml.doctype` warning names the part, what the DOCTYPE held and what Word does with such a file: it refuses one in the
main part, a header or a footer, and reads styles, settings, numbering, notes, comments and the store as absent.

### Saving

A save copies every part nothing changed byte for byte, and re-marshals only what was read. Before it writes
anything, it checks what it would write. It refuses a file Word would refuse or repair, and a save that would lose
content Word keeps. Each check has a switch on the package, and each records what it let through on `pkg.lastSave`:

| A save that would | Throws | To write it anyway | Recorded on `pkg.lastSave` |
|---|---|---|---|
| Write a child its container never admits: a run straight in the body, a table in a paragraph, a string in a run ([CR-016](docs/change-requests/CR-016-misplaced-content-refused.md)) | `MisplacedContentException` (`target.misplaced`, each child with its part, path and the fix) | `pkg.checkContentOnSave = false` | `misplaced` |
| Lose what the read skipped, where Word's save keeps it or Word won't open the file ([CR-025](docs/change-requests/CR-025-dropped-content-reported.md)) | `SaveLossException` (`save.content_lost`, each part) | `pkg.checkLossOnSave = false` | `lost` |
| Lose an attribute value the read couldn't read, where Word isn't known to refuse the document for it: a table width of `10px` ([CR-035](docs/change-requests/CR-035-universal-measures-table-widths-cell-margins.md)) | `SaveLossException` (`save.content_lost`, each part) | `pkg.checkLossOnSave = false` | `lostValues` |
| Lose what the read skipped, where Word's own save drops it too | Nothing: written without it | | `dropped` |
| Drop what a relationships part read short lost, at `repair: 'refuse'` ([CR-032](docs/change-requests/CR-032-a-relationships-part-not-well-formed.md)) | `SaveLossException` (`save.content_lost`, the part and the relationships kept) | `pkg.checkLossOnSave = false`, or load with `repair: 'word'` | `relationshipsNotRead` |
| Follow an edit in a package with a DOCTYPE in any part ([CR-033](docs/change-requests/CR-033-doctype.md)) | Nothing: every such part written afresh without its DOCTYPE, its entities expanded, so that Word opens the file (an untouched save passes each through) | | `doctypes` |

```ts
import { SaveLossException } from '@docx4j/core-ts';

try {
  await pkg.save();
} catch (e) {
  if (!(e instanceof SaveLossException)) throw e;
  pkg.checkLossOnSave = false;                      // accept the loss: e.losses names each part
  await pkg.save();
  pkg.lastSave.lost;                                // what went, each a part.skipped warning
}
```

Only a part that was read is checked, so a package loaded and saved untouched is never refused. What a load found
is on `pkg.warnings` before any save: content the read skipped (`part.skipped`, its `onSave` saying which row it
falls in), misplaced children, and integer values past what Word stores (`value.out_of_range`, which a save writes
as held and lists on `lastSave.outOfRange`). `part.checkContent()` and `pkg.checkContent()` run the first check on
request, changing nothing. Two more switches change what a save writes: `pkg.normaliseOnSave` (run properties in
Word's normal form, on by default) and `pkg.writeTimesOnSave` (the core properties' times, off by default).
`pkg.dateTimeZone` is the time zone every revision's and comment's date is written and read in. `pkg.defaultLanguage`
(`en-US`) is the language that stands in where a document names none, for the month and day names in its dates and for
text in capitals; the text model's `default_language` option comes over it for one reading. Neither is saved.

### Guides

| | |
|---|---|
| [Getting started in Node](docs/guides/getting-started-node.md) | install, load, the content API, save |
| [In a Word add-in](docs/guides/office-addin.md) | flat OPC in and out, testing add-in code in Node, bundling |
| [pptx and xlsx](docs/guides/presentationml-spreadsheetml.md) | what the PresentationML and SpreadsheetML packages give |
| [Parity with docx4j](docs/guides/parity.md) | what the goldens are, and running the harness against a newer docx4j |

Runnable code: [`examples/node/`](examples/node) (create, report, pptx, xlsx, an unzipped
directory) and [`examples/office-addin/`](examples/office-addin) (a sideloadable Word task pane
whose edit also runs in Node). `test/examples.test.mjs` runs them all, so they cannot rot.

### The content API

`Body`, `Paragraph`, `Range`, `Font`, `Table`, `InlinePicture` and `ContentControl` follow
Office JS's `Word.*` shapes (a compile-time
check keeps them assignable to a subset of those types), so add-in code runs against a
package with its `load` and `sync` lines removed. Hello World, from nothing to a `.docx`:

```ts
import { writeFile } from 'node:fs/promises';
import { WordprocessingMLPackage } from '@docx4j/core-ts';

const pkg = await WordprocessingMLPackage.createPackage({ pageSize: 'A4' });
pkg.body.insertParagraph('Hello World', 'End');
await writeFile('hello.docx', await pkg.save());
```

A new document's language is `en-US` unless you say, and never the machine's. It is what Word checks the spelling by, and
it chooses the theme's fonts:

```ts
await WordprocessingMLPackage.createPackage({ language: 'en-AU' });
await WordprocessingMLPackage.createPackage({ language: 'he-IL' });                               // its Hebrew text too
await WordprocessingMLPackage.createPackage({ language: 'en-US', eastAsianLanguage: 'ja-JP' });   // complexScriptLanguage is the other
await WordprocessingMLPackage.createPackage({ language: null });                                  // states none
```

Editing what is there:

```ts
const body = await pkg.getBody();
const title = body.insertParagraph('Report', 'Start');
title.styleBuiltIn = 'Heading1';                       // Word.Style value; title.style reads 'Heading 1'
title.alignment = 'Centered';
const [hit] = body.search('quick brown fox');          // across runs
hit.font.italic = true;                                // runs split at the boundaries
hit.insertText('slow red fox', 'Replace');             // keeps the first replaced character's formatting
body.paragraphs.at(-1)?.insertParagraph('The end.', 'After');
body.text;                                             // a paragraph per line
```

For agents, every paragraph has an address (`body/3`, or the `w14:paraId` Word wrote), and
`outline()` lists them all:

```ts
const outline = await pkg.outline();   // { paragraphs: [{ address: 'body/0', paraId, style, text }, ...], tables, headers, footers }
const p = await pkg.paragraphAt('body/3');
p?.insertParagraph('Inserted after the fourth block', 'After');
(await pkg.paragraphAt({ contains: 'Chapter 2' }))?.delete();
```

`search` and `replaceText` take Office JS's `matchCase`, `matchWholeWord` and `matchWildcards`
(Word's `?`, `*`, `[a-z]`, `<`, `>`, `@` and `(...)` groups, with `\1` in the replacement), and
`matchRegExp` for an ECMAScript regular expression, with `$1` in the replacement. A match never
crosses a paragraph.

```ts
body.replaceText('(\\d+) pages', '$1 pp.', { matchRegExp: true });
body.replaceText('(quick) (fox)', '\\2 \\1', { matchWildcards: true });
```

`range.hyperlink = 'https://example.com/'` (or `'#bookmark'` for a place in the document) makes the
range a link, styled as Word styles one: its runs take the `Hyperlink` character style, over any
character style they had, and lose their direct colour; `''` removes the links the range touches,
style and all. A document that lacks the `Hyperlink` definition gets it when it is saved.

Headers and footers are reached through the document's sections, as in Office JS:

```js
const [first] = await pkg.getSections();              // reads the header and footer parts once
first.getHeader('Primary').insertParagraph('Confidential', 'End');
first.getFooter('FirstPage').insertText('Draft', 'Start');
first.pageSetup.differentFirstPageHeaderFooter = true; // a first-page header or footer is shown only with this on
```

A section with no header of its own shows the one before it, so writing to it changes that one, as in Word. A header no section
has is made when you ask for it, and saved once you write to it. To give a section its own, which Office JS has no way to do:

```js
const [, second] = await pkg.getSections();
if (second.isHeaderLinked('Primary')) second.unlinkHeader('Primary');  // a copy of the one it was showing, as in Word
second.getHeader('Primary').insertText('Part two: ', 'Start');         // the first section's is left alone
```

`isFooterLinked` and `unlinkFooter` do the same for footers.

A style the document lacks is spliced in from docx4j's defaults, with the styles it is based on and
linked to: `await pkg.styles.ensure(['FootnoteText', 'FootnoteReference'])` returns the ids it
added, and a document that already has them keeps its styles part byte for byte. One with no styles
part gets a part holding those styles alone, so the rest of its text and its tables look as they did.
A built-in list style (`ListBullet`, `ListNumber2`, ...) brings Word's list for it, as a list of its own.

A document written by Word in another language has the built-in styles under other ids: in German, heading 2 is
`berschrift2`. `ensure` bases what it adds on the document's own styles, and where the document has the style asked for
under another id, adds a copy of the document's definition. To use the document's id instead:

```js
const id = (await pkg.styles.idFor('Heading2')) ?? 'Heading2';
await pkg.styles.ensure(id);                          // adds it only where the document has no heading 2
paragraph.styleId = id;
```

Docx4j's names are there as aliases (`addParagraphOfText`, `addStyledParagraphOfText`,
`addObject`, `getContent`), and the tree stays reachable: `paragraph.p` is the `P`,
`body.content` the live array.

### List numbering

`Emulator` is docx4j's list-numbering emulator: the label Word would paint in front of a
paragraph, given its `w:pPr`. Counters live in a `NumberingState`, one per **story** — Word
numbers the body, the headers and footers together, each notes part and each text box from their
own counters — so a caller walks a story in document order with the state for it.

```ts
import { WordprocessingMLPackage, Emulator, NumberingStates } from '@docx4j/core-ts';

const pkg = await WordprocessingMLPackage.load(bytes);
const emulator = await pkg.getNumberingEmulator();   // undefined when the document has no lists
const states = new NumberingStates();
const main = pkg.getMainDocumentPart();
const state = states.forPart(main);                  // states.forPart(headerPart), states.newStory(), ...

for (const paragraph of (await main.getBody()).paragraphs) {
  const label = emulator?.getNumber(paragraph.p.pPr, state);
  if (label) console.log(label.numString, label.isBullet, label.indResolved?.left);
}

Emulator.peek(pkg, pPr, state);        // the same answer, without taking the number
Emulator.numRefFor(pkg, pPr);          // which list and level, or why Word numbers nothing
pkg.numberingDefinitionsPart.getIndOf('3', '0');   // the indent that level contributes
```

The number formats of other scripts are written as Word writes them too, Chinese, Japanese, Korean, Thai, Hindi,
Vietnamese, Hebrew and Arabic among them. Number words (`cardinalText`) are English, whatever the paragraph's language.

Word's custom number formats are numbered as Word numbers them: `001, 002, 003, ...` and its other
zero-padded ones, Greek numerals, the Turkish and Bulgarian alphabets, and `一, 二, 三, ...`. Any other
is decimal, as in Word.

Reading labels does not unmarshal `word/numbering.xml`, so a document you only read still saves
byte for byte. After editing the numbering or styles parts, `await pkg.refresh()`.

### Lists

`Word.List` and `Word.ListItem` over the same numbering, so an add-in's list code runs here
unchanged. A paragraph knows whether Word numbers it — through its own `w:numPr` or through a
numbered style — which list it is in and what label it shows.

```ts
const body = await pkg.getBody();

for (const p of body.paragraphs) {
  if (p.isListItem) console.log(p.listItem.listString, p.listItem.level, p.text);
}

body.lists;                     // every list a paragraph of this body names, in order of first use
body.listLabels();              // Map<P, { listString, level, numId, siblingIndex, isBullet }>, in one walk
```

`listItem.listString` is the label Word paints, counted by walking the paragraph's story from
its start — Word's numbering is a running count, so that walk is the answer. Use
`body.listLabels()` when you want every label at once. A paragraph whose mark is tracked as
deleted isn't counted, as in Word: it has its level's first number, wherever it stands.

Making and changing lists:

```ts
const list = await p.startNewList();            // { bullet: true } for the bullet set
p2.attachToList(list.id, 1);                    // join it, at level 1
p2.listItem.level = 2;                          // or move it
p3.detachFromList();

list.setLevelNumbering(0, 'UpperRoman', ['(', 0, ')']);   // w:numFmt and w:lvlText "(%1)"
list.setLevelBullet(1, 'Square');
list.setLevelIndents(0, 36, 18);                // points, as Office JS
list.setLevelStartingNumber(0, 5);

const again = p4.restartList();                 // the same list, numbering again from its start
```

Without a paragraph, `pkg.numbering.newList()` makes a definition and returns its `w:numId`, and
`pkg.numbering.restart(numId)` one that numbers again from the start. Both take the identifiers to
use when the next free one is the wrong answer - two sessions allocating in one co-edited
document - checked unused, a clash throwing rather than renumbering:
`await pkg.numbering.newList({ numId: 4242, abstractNumId: 77 })`.

A level writer changes the `w:abstractNum`, so it copies that definition first when another
`w:num` shares it — the change stays local to this list. `startNewList()` is asynchronous here
(Office JS's is not): it copies its definition from docx4j's default `numbering.xml` and adds
the numbering part when the document has none.

### Change tracking

`pkg.changeTrackingMode` is Office JS's `document.changeTrackingMode`, backed by
`w:trackRevisions` in the settings part. While it is on, every edit made through the content
API writes Word's revision markup instead of changing the tree in place: an insertion becomes
`w:ins`, a deletion `w:del` with `w:delText`, a replacement a `w:del` followed by a `w:ins`, a
new paragraph's mark `w:pPr/w:rPr/w:ins`, a deleted one `w:pPr/w:rPr/w:del`, and a formatting
change keeps what was there in `w:rPrChange` or `w:pPrChange`. The author is `pkg.author` and
the date `pkg.trackedChangeDate` (now, unless you fix one).

```ts
pkg.author = { name: 'Ada Lovelace' };      // the same author phase G's comments use
pkg.changeTrackingMode = 'TrackAll';           // await pkg.setChangeTrackingMode(...) on a loaded package
body.search('quick brown fox')[0].insertText('slow red fox', 'Replace');
body.replaceText('colour', 'color');           // returns the number replaced, tracked like any other edit

body.text;                                     // the accepted view: w:ins in, w:del out
body.getText({ view: 'original' });            // the other way round

for (const change of body.getTrackedChanges()) {
  change.type;        // 'Added' | 'Deleted' | 'Formatted'
  change.author; change.date; change.text;
  change.getRange();  // where it is
}
body.acceptAll();     // or rejectAll(), or accept()/reject() one at a time
```

`getTrackedChanges()` is also on `Paragraph` and `Range`. Text and searches read the accepted
view throughout, so an agent sees the document as it will read once the changes are taken. A moved
paragraph is listed as its two halves, and accepting or rejecting either resolves the whole move,
as Word's Review tab does. `accept()` and `reject()` return whether they acted: a change already
resolved since it was listed, by its own view or another, is left alone and gives `false` (Office
JS's return nothing).

A body is one story. Every story at once - the main document, each footnote, endnote and comment,
the headers and footers in the order the sections reference them, and the text boxes in each - is
the package's, as docx4j lists it (`TrackedChanges.in`), with docx4j's kind and the part of each
change. The listing and the resolve-all verbs take a filter: docx4j's conditions as an object, which
travels as JSON, or a function over each single change. A group of touching changes is listed whole
when any of its pieces matches, and resolved only in the pieces that match:

```ts
for (const change of await pkg.getAllTrackedChanges()) {
  change.kind;        // docx4j's: 'RUN_INSERTION', 'PARAGRAPH_MARK_DELETION', 'TABLE_PROPERTIES', ...
  change.part.partName.name;   // '/word/document.xml', '/word/footnotes.xml', '/word/header1.xml', ...
}
await pkg.rejectAllRevisions({ authors: ['Author B'] });
await pkg.acceptAllRevisions({ types: ['Deleted'], from: '2026-10-01', parts: ['/word/document.xml'] });
await pkg.acceptAllRevisions((change) => change.author === 'Claude');
body.acceptAll({ kinds: ['RUN_DELETION'] });   // one story; a deleted paragraph's text goes, its mark stays
```

The conditions are `authors`, `types` (Office JS's names or docx4j's `ADDED`, `DELETED`,
`FORMATTED`), `kinds`, `from` (inclusive) and `to` (exclusive), and `parts` (a part or its name).
A key or a value the filter does not know throws a `TypeError`, before anything is resolved. With a
filter, what no change owns (a `w:cellMerge`, a `w:numberingChange`) is left alone; without one it is
swept, as before. Each verb returns how many listed changes had a matching piece.

A document whose styles or numbering part cannot be read is refused by `getBody()` and the rest of the
content API ("The document cannot be opened: its styles part could not be read, ..."), and by
`getAllTrackedChanges()`. The two resolve-all verbs read it all the same, as docx4j's do, since resolving
a change reads no style; a save then copies that part as it was.

To record one caller's edits without touching the document's own setting - an agent working in a
document whose `w:trackRevisions` belongs to its owner - use `withTracking`. Nothing is written
to the settings part, and the author, date and mode are put back when `fn` returns or throws:

```ts
await pkg.withTracking({ author: { name: 'Agent' } }, () => {
  body.replaceText('colour', 'color');
});
```

Calls nest. While two overlap, the later one's author and mode apply to every edit, since nothing
can tell which asynchronous call an edit came from: await one before starting another when they
must be recorded as different authors. A revision is dated to the minute, as Word dates them, and
its id is above every annotation id in the document, including those in parts nobody has read.

### Comments

`getComments()` on the body, a paragraph or a range, and `insertComment` on a range or a
paragraph, over the four parts Word writes (`w:comments`, `w15:commentsEx`, `w16cid` and
`w:people`, plus `w16cex` when the document has one); threads, `resolved` (`w15:done`) and
`delete()` keep them all in step, and any of the parts the document lacks is created with its
relationship, content type and the `CommentText` and `CommentReference` styles.

```ts
pkg.author = { name: 'Ada Lovelace', initials: 'AL', email: 'ada@example.com' };   // whose comments these are

const [hit] = body.search('quick brown fox');
const comment = await hit.insertComment('Is this the right idiom?');
await comment.reply('Yes, Word writes it this way');
comment.resolved = true;                       // w15:done

for (const c of await body.getComments()) {    // document order, replies nested
  console.log(c.authorName, c.creationDate, c.content, c.replies.length, c.getRange().map((r) => r.text));
  if (c.resolved) await c.delete();            // the comment, its replies, the markers and every side entry
}
```

`insertComment` and `reply` take the author, initials, date and `w:id` when they are not the
package's - a comment made by another person in a co-edited document - and paragraphs as well as
a string. A chosen id is checked unused, and a clash throws:

```ts
await hit.insertComment('Checked', { author: { name: 'Grace Hopper' }, date: new Date('2026-09-27T10:15:00Z'), id: 42 });
await hit.insertComment([p1, p2]);             // w:p elements, for rich content
```

### XML in

A whole `word/document.xml` becomes the main document part's contents with `setXml`, and a
fragment (one or more `w:p`, `w:tbl`, ... as written inside `document.xml`, standard prefixes
declared for you) goes in through `insertXml`:

```ts
main.setXml(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Hello World</w:t></w:r></w:p><w:sectPr/></w:body>
</w:document>`);
const body = await main.getBody();
await body.insertXml('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>From XML</w:t></w:r></w:p>', 'Start');
```

`insertOoxml` takes a whole Word document as Flat OPC (`pkg:package`), as Word's does, and reads it in as
Word 365's `insertOoxml` does: the pictures and other parts it refers to copied, the styles it uses that the
document lacks copied (the document's own win), each of its lists a new one, its notes copied, its last section
dropped ([CR-005](docs/change-requests/CR-005-opendope-processor.md) section 11.6). A style or list the package
names but doesn't define reads as Word reads it: the default style, and Word's default list. It is placed as Word places
it, as a paste (section 11.7): one paragraph goes in inline; several split the paragraph there, the package's first
paragraph taking the text before in its own properties and its last the text after in that paragraph's.

Typed content is built with the objects package's generated factories and appended with
`addObject` (docx4j) or `insertElement`, which links parent pointers and rejects what a body
cannot hold:

```ts
import * as el from '@docx4j/generated-objects-ts/el/org_docx4j_wml';
body.addObject(el.p({ content: [el.r({ content: [el.t({ value: 'Hello World' })] })] }));
```

A part that cannot be unmarshalled throws `PartUnmarshalException`, whose message names the part
and, where the parser supplies a position (xmldom in Node; not a browser), the element or attribute
and its line: `/word/styles.xml: w:sz/@w:val (line 7): Argument [NaN] must be an integer, but it is not a number.`
`partName`, `location`, `line` and `column` are fields of their own.

### XPath over the document

`pkg.selectObjects(xpath)` evaluates an XPath over a part - the main document part unless you pass
another - and answers as docx4j's `getJAXBNodesViaXPath` does: for each hit, the node, the tree
object behind it and its path. `body.select(xpath)` gives the content-API view instead, where the
element has one (`Paragraph`, `Table`, `TableRow`, `TableCell`, `ContentControl`, a `Range` for a
run):

```ts
const hits = await pkg.selectObjects("//w:p[w:pPr/w:pStyle/@w:val='Heading1']");
hits[0].object;         // the P itself, not a copy: change it and the document changes
hits[0].path;           // '/w:document/w:body[1]/w:p[3]'

for (const heading of await body.select("//w:p[w:pPr/w:pStyle/@w:val='Heading1']")) {
  if (heading instanceof Paragraph) heading.styleBuiltIn = 'Heading2';
}
```

The prefixes are the objects package's (`w`, `r`, `wp`, `a`, ...), and `namespaces` adds others.
Each call evaluates a fresh snapshot of the part, so what it selects is never stale and changing the
snapshot's DOM changes nothing. The answers are held to docx4j's own by the XPath goldens (CR-006).

### Tables, pictures and content controls

`Table`, `TableRow` and `TableCell` are Office JS shapes too; a cell is a `Body` of its own, so
everything above works inside one:

```ts
const table = body.insertTable(3, 2, 'End', [['Item', 'Price'], ['apples', '$20']]);
table.styleBuiltIn = 'TableGrid';           // Word.Style value; table.style is then 'Table Grid', table.styleId 'TableGrid'
table.headerRowCount = 1;                   // w:tblHeader: the row repeats on every page
table.getCell(1, 1).value = '$25';
table.addRows('End', 1, [['pears', '$30']]);
table.values;                               // [['Item', 'Price'], ['apples', '$25'], ['pears', '$30']]
body.paragraphs[4].parentTableCell?.cellIndex;
```

A picture adds its own `ImagePart`, the relationship and a `w:drawing` sized from the image's
pixels and resolution (96 dpi when the file declares none, as docx4j does), scaled down if it
is wider than the text area:

```ts
const picture = body.insertInlinePictureFromBase64(pngBase64, 'End', { altTextDescription: 'The logo' });
picture.width = 144;                        // points; the height follows the aspect ratio
picture.imageFormat;                        // 'Png'
await body.inlinePictures[0].getBase64();
```

`insertOoxml` takes what Word's does, a flat OPC `pkg:package` string: the body content comes
over with the parts it references (images, embedded objects) copied in under fresh names and
relationship ids. A bare fragment works too, as `insertXml`.

```ts
await body.insertOoxml(await other.saveFlatOpc(), 'End');       // or an add-in's getOoxml() string
```

Content controls (`w:sdt`) are read at block, row, cell and run level:

```ts
for (const control of body.contentControls) {
  console.log(control.form, control.type, control.title, control.tag, control.text);
}
body.contentControls[0].insertText('Jane Doe', 'Replace');
body.contentControls[1].delete(true);       // unwrap, keeping what it held
```

`Font` and `Paragraph` reads report **effective** formatting - the document defaults, the style
chain and the numbering level resolved, as Office JS reports it - through docx4j's
`PropertyResolver` (CR-001 Phase B step 2). Writes are always direct formatting, and
`paragraph.getFont({ direct: true })`, `range.getFont({ direct: true })` and
`paragraph.formatting({ direct: true })` read the direct values.

```ts
const p = (await pkg.getBody()).paragraphs[0];
p.font.size;                                 // 14: the style's w:sz, not the run's
p.getFont({ direct: true }).size;             // 0: the run states none
p.alignment;                                 // 'Left' when nothing states a w:jc, as Word lays it out
p.formatting({ direct: true }).alignment;     // 'Unknown'
p.effectivePPr;                               // docx4j's resolved w:pPr, for anything the view does not cover
```

### Custom XML and content controls

`pkg.customXmlParts` is Office JS's `CustomXmlPartCollection` over the custom XML data storage
parts, with XPath 1.0 over their DOM: `document.evaluate` in a browser or a Word add-in, the
optional peer dependency [`xpath`](https://www.npmjs.com/package/xpath) in Node (`npm install
xpath`; `pkg.xpathEngine` takes any other engine). One `await` warms it, and the node model is
synchronous from then on:

```ts
const parts = await pkg.customXmlParts.load();        // parses the DOMs, warms the XPath engine
const data = pkg.customXmlParts.getItem('{8B049945-9DFE-4726-9DE9-CF5691E53858}');
data.selectSingleNode('/invoice/customer/name').text;         // 'Joe Bloggs'
data.selectNodes('/invoice/items/item').map((n) => n.text);
data.documentElement.appendChildNode('<note>paid</note>');
```

A content control's `xmlMapping` is its `w:dataBinding`, and the two directions are docx4j's,
under docx4j's names:

```ts
const control = (await pkg.getBody()).contentControls[0];
control.xmlMapping.isMapped;                          // true
control.xmlMapping.xpath;                             // '/invoice[1]/customer[1]/name[1]'
control.xmlMapping.customXmlNode.text;                // 'Joe Bloggs'

await pkg.customXmlParts.applyBindings();             // docx4j BindingHandler: XML -> controls
control.insertText('Jane Doe', 'Replace');            // writes through to the bound node as well
await pkg.customXmlParts.updateFromContentControls(); // docx4j: controls -> XML
```

That last pair matters: Word refreshes a bound control from the custom XML part when it opens a
document, so an edit that only touched `w:sdtContent` would not show. Text written into a bound control by
any route, `cell.value` and `paragraph.text` included, goes to its node too.

Word reads a bound control as plain text, one paragraph, and repairs a file where one holds more, losing
text. So bind a control in each cell, or round one cell, not round a table row, several cells, a table of several,
a cell that holds a table or other controls: such a control is left as it is by both calls, which say so in the result's
`notes`, and `setMapping` refuses to make one round a row, cells or another control. Nor does a control go inside a bound one:
`insertContentControl` and `insertOoxml` refuse it there.
One holding several paragraphs is cut to one when it is filled, with a note of what went.
A bookmark round a control's text, or reaching out of it, is kept round the new value; one on part of the text goes, and so does a comment there, each with a note, as in Word (section 77).
An empty value, text or XHTML, shows the control's placeholder. A control whose XPath can't be evaluated is left, with the reason in `notes`, and the rest are filled.
An edit that would give a bound control a second paragraph is refused (CR-002 sections 61, 73 and 75), rich text bound to plain text
included, where Word would drop it without a word. A check box is ticked for exactly `true` or `1`, as Word ticks it.

A date control's date and the text it shows are two things, and Word goes by the text when it saves. `setDate` sets both, and the
linked data with them. Setting `fullDate` alone leaves the text, so Word's next save would undo it:

```ts
const date = control.datePickerContentControl;
date.setDate(new Date('2026-05-05'));                 // 5 May, in the control's own format and language
date.setDate(undefined);                              // no date: the placeholder, and the data emptied
```

The text model reads a linked control as Word shows it, filled or not: the date in its format, a list's text, a repeating
section's item for each node, with `sdt.binding_differs` where the document stores something else (`bindings: 'surface'` reads
what is stored).

A node holding a whole Word document as Flat OPC (`pkg:package`) fills a control tagged
`od:progid=Word.Document` through its `od:xpath` entry, and Word's own rich text control mapped by
`w15:dataBinding`, as Word 365 fills them: the document's content with its pictures and notes, its
styles copied where the document lacks them and each list a new one (CR-005 section 11). The options
are `applyBindings({ fragments: { route, keepSourceFormatting, w15FlatOpc, w15Mapping } })`: route
`'altChunk'` writes docx4j's `w:altChunk` for Word to resolve instead, `keepSourceFormatting` is Word's
"keep source formatting", `w15FlatOpc: 'leave'` leaves Word's own control as stored, and
`w15Mapping: 'drop'` removes its `w15:dataBinding` once filled.

A new part comes with its properties part, a fresh `ds:itemID` and the relationship from the main
document part (Word drops a custom XML part the main part does not relate to):

```ts
const part = pkg.customXmlParts.add('<greeting xmlns="http://example.com/g"><to>World</to></greeting>');
// or with the itemID and part name to use, checked unused: { itemID: '{4B0E8F1A-...}', partName: '/customXml/item7.xml' }
control.xmlMapping.setMapping('/ns0:greeting[1]/ns0:to[1]', "xmlns:ns0='http://example.com/g'", part);
control.xmlMapping.setMappingByNode(part.selectSingleNode('/ns0:greeting/ns0:to', "xmlns:ns0='http://example.com/g'"));
```

Controls are created by wrapping what is there, and the kind-specific views are Office JS's:

```ts
const control = paragraph.insertContentControl('CheckBox');   // also on body and range
control.checkboxContentControl.isChecked = true;              // shows ☒, as Word does
control.title = 'Applies';  control.appearance = 'Tags';  control.cannotDelete = true;

const list = body.paragraphs[1].insertContentControl('DropDownList').dropDownListContentControl;
list.addListItem('Apples', 'apples');
```

### A document's text

`Texts.of` reads a package's text as docx4j's text model does, by the portfolio's specification: the text as it is with the
tracked changes accepted (`view: 'original'` or `'markup'` for the others), in order, with its footnotes, text boxes, list
labels and tables. `PlainText.of` writes it, and `MarkdownExporter.export` writes Markdown.

```ts
import { WordprocessingMLPackage, Texts, PlainText } from '@docx4j/core-ts';

const pkg = await WordprocessingMLPackage.load(bytes);
const result = await Texts.of(pkg, { include: 'headers,footers', fields: 'update' });
PlainText.of(result);
result.warnings;                      // what couldn't be read, and where
```

- A field shows its stored result, or under `fields: 'update'` what Word's update would give it: formulas, `IF`, `REF`, `SEQ`,
  document properties, list numbers. Numbers are in the document's own symbols, dates in `pkg.dateTimeZone`, and month and day names
  are Word's own, or Windows' for a region Word doesn't know; a Japanese date has its era, `令和9年12月8日`. A text with a number in it takes a number format, `$14.55` under `\# "0.0"`, as Word works it out, but a date is never added up. `\* Upper` and the other capitals go by the field's language. Word's plain mistakes aren't copied, nor is the accent it
  drops from a French capital ([the list](docs/change-requests/CR-042-the-language-policy.md#136-what-isnt-copied-from-word)). `\* CardText` and the other number words are computed in English alone. A field that
  needs a page layout, the clock or another file (`PAGE`, `DATE`, `INCLUDETEXT`) keeps its stored result. One the document
  never ends is ordinary text, its code too, as Word shows it; `field.no_end` in the warnings says where. `field.error_result` says where
  a field shows one of Word's error messages and no value, and `field.differs_from_word` where a value is computed and Word shows an error.
- An equation is LaTeX between `$`. SmartArt's text comes after the paragraph holding it.
- An `altChunk` of plain text, or holding a Word document, is read at its place. One of HTML, MHT or RTF isn't, and
  `altchunk.not_expanded` in the warnings says so.
- Not read yet: a chart's text, and the text of an embedded workbook, presentation or document.

Reading changes nothing in the package. The options and their defaults are on `TextOptions`
([CR-012](docs/change-requests/CR-012-text-model.md)).

### Fonts

Two questions, kept apart as they are in docx4j: which **document** font formats each character
of a run, and which physical face draws that name.

`RunFontSelector` answers the first. It resolves the run's effective properties, resolves every
theme reference (`w:asciiTheme` and friends) through the theme part for the document's
`w:themeFontLang`, and then walks the text through the [MS-OI29500] 17.3.2.26 character-range
table, folding the answer into spans:

```ts
const main = pkg.getMainDocumentPart();
const selector = await main.getRunFontSelector();

selector.spans(paragraph.pPr, run.rPr, 'Hello 日本 שלום');
// [ { text: 'Hello ', documentFont: 'Calibri', bold: false, italic: false,
//     cs: false, rtl: false, script: 'LATIN' },
//   { text: '日本',   documentFont: 'MS Gothic', ..., script: 'CJK' },
//   { text: ' ',      documentFont: 'Calibri',  ..., script: null },
//   { text: 'שלום',   documentFont: 'Calibri',  ..., script: 'HEBREW' } ]

selector.documentFontFor(paragraph.pPr, run.rPr, 0x1F600);   // one code point
selector.asciiFontName(effectiveRPr);                        // what `font.name` reports
selector.defaultFont;                                        // the document's default face
```

`w:cs` and `w:rtl` are read **by value** (`<w:cs w:val="0"/>` turns an inherited complex-script
flag off), the symbol fonts are matched case-insensitively, and the space between two East Asian
words takes the ascii font — each of those verified against Word, in docx4j's CR-016.

A package with **no theme part** is read as coming from a particular version of Word:
`pkg.fonts.defaultTheme` is `'2023'` (Word 365: Aptos Display / Aptos), `'2013'` (Calibri Light /
Calibri) or `'2007'` (Cambria / Calibri). `createPackage()` gives a new package that theme's
theme part, as Word does, so a document created here and one created by docx4j resolve alike.
East Asian and right-to-left text takes that theme's font for the language in `w:themeFontLang`, with
a theme part or without. Where the document names no East Asian language, Word uses its
installation's; `pkg.fonts.defaultEastAsiaLanguage` stands in for that here (`'ja-JP'`; `''` for none).

A package that states **no document defaults** is read as Word 365 reads it: the theme's minor font
at 12 pt, 8 pt after each paragraph, lines at 278/240. That is decided per element, so a
`w:docDefaults` with a `w:rPrDefault` and no `w:pPrDefault` gets Word's spacing alone.
`DocumentDefaults` (`./model`) is the rule.

`Mapper` answers the second question, over a `FontRegistry` the caller supplies — the names the
consumer can actually draw with. `IdentityPlusMapper` takes the font itself where the registry
has it, then the document's embedded form, a variant of the name, docx4j's measured substitute
table (`font-substitutes.xml`: Arial to Arimo, Calibri to Carlito, Cambria to Caladea, Aptos to
Akasia), the document's own `w:altName` chain, a face of the same class, and finally what Word
itself draws a font it cannot find:

```ts
const mapper = await main.getFontMapper();       // IdentityPlusMapper over DEFAULT_FONT_REGISTRY
mapper.get('Calibri');                           // PhysicalFont { name: 'Carlito Regular', familyName: 'Carlito' }
mapper.getDecision('Calibri');                   // { source: 'METRIC_CLONE', via: null, widthError: '0.07% ...' }

await main.fontsInUse();                         // every name the document could ask for
await main.getStylesInUse();                     // the style ids used directly

// your own font environment
const mine = new IdentityPlusMapper(new SimpleFontRegistry(faces.map((f) => new PhysicalFont(f.fullName, f.family))));
await main.getFontMapper(mine);
```

The default registry is the faces docx4j's four font jars carry, which is the environment the
parity goldens were made in. Reading font files (`PhysicalFonts.discover`, glyph coverage, font
metrics) is a later CR; the `Mapper` interface is what a consumer with `fontkit` plugs into.

### pptx and xlsx

The Open Packaging layer is one layer for all three formats: a `.pptx` and an `.xlsx` load, round
-trip byte for byte and save exactly as a `.docx` does, with their parts typed by the same object
model. What they do not have is the content API, which is WordprocessingML.

```ts
import { PresentationMLPackage, SpreadsheetMLPackage } from '@docx4j/core-ts';

const deck = await PresentationMLPackage.createPackage({ slideSize: 'SCREEN16x9' });
await deck.addSlide();
deck.slideParts;                              // in p:sldIdLst order; .slideMasterParts, .slideLayoutParts

const book = await SpreadsheetMLPackage.createPackage();
const sheet = book.createWorksheetPart('Sales');   // the tab, its r:id and the worksheet part
book.worksheetParts;                          // in `sheets` order; .sharedStringsPart, .stylesPart
```

Both follow docx4j's part set, so the files open in PowerPoint and Excel; the detail is in
[docs/guides/presentationml-spreadsheetml.md](docs/guides/presentationml-spreadsheetml.md).

### Use in Node: running add-in code against a package

`@docx4j/core-ts/office-js` is a `Word` shim: `Word.run(pkg, fn)` gives the callback a
`context` whose `document.body` is the package's body, `load()` is a no-op and `context.sync()`
resolves what was asynchronous. An add-in's batch therefore runs unchanged in a test, in CI,
or on a server, with the saved `.docx` as the assertion — and a member this package does not
implement throws `NotSupportedError` naming it, rather than doing nothing.

```ts
import { WordprocessingMLPackage } from '@docx4j/core-ts';
import { Word } from '@docx4j/core-ts/office-js';

const pkg = await WordprocessingMLPackage.load(bytes);
await Word.run(pkg, async (context) => {
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load('text');
  await context.sync();

  paragraphs.items[0].styleBuiltIn = Word.Style.heading1;
  for (const range of context.document.body.search('draft')) range.font.highlightColor = '#FFFF00';
  context.document.properties.lastAuthor = 'an add-in';
  context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;

  const ooxml = context.document.body.getOoxml();   // a ClientResult, as in Office JS
  await context.sync();
  ooxml.value;                                      // the flat OPC package
});
await writeFile('edited.docx', await pkg.save());
```

The callback's `context.document` is typed `ShimmedDocument`, so add-in code that uses
`paragraphs.items`, `load('items/text')`, `getFirst()` or `getCount().value` type-checks here as it
does against Office JS.

`Word.supported` is the set of `Class.member` strings this package implements
(`Word.supported.has('Body.insertParagraph')`), generated from the compile-time subset, so a
tool can check a script before running it. The selection an add-in edits is passed in:
`Word.run(pkg, fn, { selection })`.

`toApiScript` goes the other way: given a paragraph, a range or an element, it emits the
content-API calls that reproduce it, falling back to `insertXml` for what the verbs cannot say.

```ts
import { toApiScript } from '@docx4j/core-ts/model';

await toApiScript(body.paragraphs[1]);
// const p1 = body.insertParagraph('Chapter 1', 'End');
// p1.styleBuiltIn = 'Heading1';
// p1.alignment = 'Centered';
// const r1 = p1.insertText(' (draft)', 'End');
// r1.font.italic = true;
```

The bundling rules for an add-in, and a complete sideloadable example, are in
[docs/guides/office-addin.md](docs/guides/office-addin.md). A generated script reproduces the
document's *markup*, so it emits direct formatting only, not the effective values the reads
report (CR-001 Phase B step 2).

## Development

```
npm ci                              # the locked dependencies from npm
npm run typecheck && npm test       # test = build, then node --test test/*.test.mjs
npm run typecheck:examples          # examples/office-addin (also run by npm run typecheck)
npm run generate                    # src/office-js/supported.generated.mts from test/office-js-subset.ts
npm run generate:fonts              # src/model/fonts/*.generated.mts from a docx4j checkout
```

`npm run generate` is committed output: the build does not depend on the script, but `npm test`
regenerates it so that `Word.supported` stays in step with the Office JS subset.
`npm run generate:fonts` is committed output too, re-run when docx4j's font tables change; it
reads a sibling `../docx4j` checkout and records the commit it ran against in each header.

The parity goldens under `test/golden/` are docx4j's own answers for 45 documents, produced by
the Java harness in [`test/java/`](test/java/README.md) and compared by `test/parity.test.mjs`.
They are regenerated by hand when docx4j or the fixtures change, and weekly by
`.github/workflows/parity.yml`, which opens a pull request when docx4j's answer moves.

Releases are published to npm from GitHub Actions; see `RELEASING.md`.

## Licence

Apache-2.0, as docx4j. See NOTICE.
