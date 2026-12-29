# Word unlinking a header: CR-002 section 71's round

Jason, 29 December 2026, to a plan whose second step was "Header links: run the short Word test through the portfolio session,
then add `isHeaderLinked` and `unlinkHeader`, plus the same for footers": "proceed in the order suggested". Office JS gives an
inheriting section the earlier section's header, with no way to tell and none to unlink it, so this round has Word 365 do it
through its object model (`HeaderFooter.LinkToPrevious`, the ribbon's Link to Previous), as a trusted script, `header-link`, the
bridge's `script` verb. Round `core-ts-header-link`.

## What the round asks

1. Unlinked, does a section's header start as a copy of the one it was showing, or empty? In which style?
2. What a copy carries: its formatting, a picture's and a link's relationships, a field, a table, and a tracked insertion; and
   which ids are made new (a bookmark's name, a content control's id, `w14:paraId`, a revision's id).
3. Which references the section gains: the one unlinked, or all six.
4. A third section that inherits: does it now show the second's?
5. A type no section has, and a type whose switch is off.
6. What `LinkToPrevious` reads: in the first section, in one inheriting, in one with its own, and where no section has any.
7. Linked again: is the section's own header taken away, and what does the next section show?
8. With Track Changes on: is any of it recorded?
9. Does reading `LinkToPrevious` alone change the saved file?

## The input

The job brings these by fixed name, all built by `../build-link.mjs`, the same bytes on every build. Purpose-built, no corpus
content. Each section has two paragraphs, `Sn first` and `Sn last`.

- `link-three.docx`: three sections. The first has a primary header, `S1 header`, and footer, `S1 footer`; the others have none.
- `link-none.docx`: two sections, no header or footer.
- `link-six.docx`: two sections, both with a different first page, odd and even pages different. The first has all six, each
  `S1 header default`, `S1 footer even` and so on; the second none.
- `link-rich.docx`: two sections. The first's primary header holds a centred bold-marked paragraph, a bookmark, a link, a PAGE
  field, an inline picture, a block content control, a table and a tracked insertion; the second has none.
- `link-own.docx`: three sections. The first has `S1 header`, the second its own, `S2 header`; the third has none.

## The cases (`cases.tsv`, one `.docx` each)

Each case starts from a fresh copy of its input. A step is `ActiveDocument.Sections(n).Headers(k).LinkToPrevious = False` (or
`True`, or `.Footers(k)`), k being 1 primary, 2 first page, 3 even pages.

| Case | Input | Steps | Tracking |
|---|---|---|---|
| l00 | `link-three` | none, and nothing read: open and save | off |
| l01 | `link-three` | none; the reading below only | off |
| l02 | `link-three` | section 2, header 1, False | off |
| l03 | `link-three` | section 2, header 1, False; then `Sections(2).Headers(1).Range.InsertBefore "TWO "` | off |
| l04 | `link-three` | section 3, footer 1, False | off |
| l05 | `link-three` | section 2, header 2 (first page), False | off |
| l06 | `link-none` | section 2, header 1, False | off |
| l07 | `link-six` | section 2, header 2 (first page), False | off |
| l08 | `link-six` | section 2, header 3 (even pages), False; then footer 1, False | off |
| l09 | `link-rich` | section 2, header 1, False | off |
| l10 | `link-own` | section 2, header 1, True | off |
| l11 | `link-own` | section 3, header 1, False | off |
| l12 | `link-own` | section 2, header 1, False, where it is unlinked already | off |
| l13 | `link-three` | section 2, header 1, False; then True again | off |
| l14 | `link-three` | section 1, header 1, False; then True | off |
| l15 | `link-three` | section 2, header 1, False | on |
| l16 | `link-own` | section 2, header 1, True | on |

A step that raises is recorded and the script goes on to the next; the document is saved whatever happened.

The cases with a `True` step (l10, l13, l14 and l16) run last, after all the others and their `-bare` runs, and each case's files
and rows are copied to the results as soon as it ends. Linking a header that has content of its own discards it, and Word may ask
first; if it does, the job times out there and only those cases are lost. The script answers no prompt.

## What each row of `cases.tsv` records

One row a step, and one with an empty step for l00 and l01, tab-separated: `case`, `file`, `input`, `step`, `error` (empty if
none), and `before` and `after`. Those two are the reading, taken before and after the step (l00 has none, l01 one): for every
section n, each of its six k, as `n.H1=<LinkToPrevious>|<Exists>|<text>`, the footers as `n.F1`, joined by ` ; `. The text is
`.Range.Text`, a paragraph mark shown as ¶ and any other control character as `\xNN`. `note` is anything else the script saw.
`word.json` records `Application.Build` and `Application.Version`.

**Reading may make headers**, as Office JS's `getHeader` does, so each case from l02 on is run twice: `<case>.docx` with the
readings, and `<case>-bare.docx` with its steps alone and nothing read. That is 2 files for l00 and l01 and 30 for the rest.

## How the script works

As `table-split`'s:
- It works in a local temp folder and copies the results to `<Dir>\header-link`.
- It never sets an application option. The one document property it sets is the next line's.
- Each document gets `RemovePersonalInformation = True` before its save. The tracked insertion's author in l09 becomes `Author`,
  which is fine: the round asks whether the insertion is copied, not whose it is.
- It leaves Normal.dotm alone and keeps its saves out of Word's recent files.
- It puts `AppWindowPos` back if Word moves it.

Saves are `.docx` (`wdFormatXMLDocument`), in the compatibility mode the document opened in.

**Self-checks** (exit 2, keeping what it made): every save is a zip whose `word/document.xml` parses; a tracking-off save holds
no `w:trackRevisions`, a tracking-on save holds it; Word exited. A missing input exits 3 before Word starts.

## The results

Word's saves, `cases.tsv` and `word.json` go in `../results-link/` with a SHA-1 manifest, and CR-002 section 71 records the
answers.
