# CR-040: Word's emoji, read and written as Word 365 does (WD REQ-601's `w16se:symEx`)

**Status:** Proposed 2026-12-22, docs only (Jason: "The emoji port: Run a short Office JS round then write the CR",
22 December 2026). The port's scope includes the four gaps found against docx4j's tracked-change fixes (Jason: "fold
all four into the emoji port", 22 December 2026; recorded first in CR-034 section 8).
- **Phase 0 is done** (section 4): the Office JS round `core-ts-emoji` ran on 22 December 2026, 12 jobs, all silent.
  Office JS reads each `w16se:symEx` as the two characters `12` (U+0031 U+0032), as it reads a `w:sym` as `(`. Its
  `search('😀')` finds no such emoji. Word deletes and formats the emoji's run whole. A tracked deletion writes the
  `Fallback` as `w:delText`, and Reject All writes it back as `w:t`. `test/emoji/build.mjs` writes every input and
  script, and `test/emoji/results/` holds Word's reports and saves.
- **D1 to D5 and D7 are decided as recommended** (Jason: "CR-040's decisions as recommended; commit", 22 December
  2026; section 5). D6 is settled by the round. The Office JS readers give Office JS's `12`, and the text model and the
  tracked changes give the character. The emoji is one item to the writers, and a deletion renames every branch. The load
  pass keeps CR-010's rule, and an inserted emoji is plain text. A three-job Office JS round on `search` over an emoji is
  phase 1's first step (D7 (a)).
- **Phase 1 is implemented** (Jason: "implement CR-040" and "commit", 22 December 2026; section 6.1). D7's round
  `core-ts-emoji-search` ran first (section 4.2): to Office JS's `search` an emoji is atomic, so a hit takes its `12`
  whole or leaves it. Sections 3.1 to 3.6 are built as decided, with that search rule. `test/emoji.test.mjs` holds both
  rounds' jobs, run through the Word shim, to Word's reports and saves, and mirrors docx4j's `TrackedChangesEmojiTest`.
- **Done**, and released in 0.10.0 (2027-01-02), section 6.2 with it. Committed `5458739` (Jason: "commit", 22 December 2026). Phases 0 and 1 are the CR's two; nothing is left
  open.
- **Section 6.2 is implemented** (Jason: "yes to both" and "commit", 22 December 2026): docx4j-python's two rules for a
  `Range` made from offsets. An edge inside an emoji widens to take it whole, and an insertion point inside one is refused
  with `InvalidArgument`. Office JS makes no such range. One difference from docx4j-python is left for Jason: its
  `split_at` moves an offset inside an emoji to the emoji's edge, where `splitAt` here refuses it.

**Counterparts:**
- WD 0.104's REQ-601 (portfolio `30e2e93`, 28 November 2026) maps `w16se:symEx` to the character its `w16se:char`
  names. WD 0.105 (`12264ea`) gives nothing where the value names no character. REQ-307's branch text counts it, so
  Word's own form raises no `mce.branches_differ`.
- docx4j:
  - `e84af0b92` (CR-046 §11, 28 November 2026, released in 17.3.7): the text model reads the character
    (`Texts.symExText`, public since `2238db2f2`).
  - `2238db2f2` (22 December 2026, `VERSION_17_3_10`, unpushed): a tracked change's text reads a run-level
    `mc:AlternateContent`'s branch and the character, and an emoji keeps two changes apart.
  - `d9ed3e000` (the same day): deleting and restoring rename inside each branch of a run-level
    `mc:AlternateContent`, as Word's round `symex5` saves a deleted emoji.
  - `TrackedChangesEmojiTest` holds both.
- docx4j-python `af97529` (22 December 2026, unpushed): the text model, tracked-change text, and its content API's
  walker taking the emoji's element as one run item, as it takes `w:sym`. Its Office JS character model gives the
  emoji's character, which phase 0 shows Office JS doesn't (section 4.1); python is told.
- The editor reads and edits through this package's content API, so every gap in section 2 reaches its users.

## 0. Summary

Word 365 writes an emoji as an `mc:AlternateContent` in the run. Its `mc:Choice Requires="w16se"` holds a
`w16se:symEx` naming the character, and its `mc:Fallback` holds the character as text. Word reads the `Choice`.
This package understands `w16se`, so every reader takes the `Choice`. None of them knows `w16se:symEx`, so each reads
the emoji as nothing:
- the text model;
- the Office JS readers: `Paragraph.text`, `Body.text`, `search` and `Range`;
- the tracked changes' text.

The writers work on what the readers see, so a delete or formatting over a span holding an emoji passes it by. The load
pass compares the branches' text, finds the `Choice` empty and the `Fallback` not, and warns
`mce.branches_differ` on every emoji in a Word 365 document.

The port gives the emoji its character in the text model and the tracked changes. In the Office JS readers it gives
Office JS's own characters, `12`, as this package gives `w:sym`'s `(` (D1). It makes the emoji one item for the
writers, and writes a deletion and its rejection as Word does.

## 1. Word's form

Word's save of symex1's `s03-read-choice` (`test/mc-rpr/symex/`, Word 16.0.20326.20318) writes each emoji as:

```xml
<w:r>
  <w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"><w:rFonts w:ascii="Segoe UI Emoji" .../></mc:Choice>
    <mc:Fallback><w:rFonts w:ascii="Segoe UI Emoji" .../></mc:Fallback></mc:AlternateContent></w:rPr>
  <mc:AlternateContent>
    <mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></mc:Choice>
    <mc:Fallback><w:t>😀</w:t></mc:Fallback>
  </mc:AlternateContent>
</w:r>
```

The `w:rPr`'s element is CR-034's, resolved on every read since `dfce2cb`. The run's element is this CR's. What the
rounds have measured:
- **symex1** (28 November 2026): Word reads the `Choice` and never the `Fallback`. `char` is hex in either case, with
  leading zeros. Two `w16se:symEx` in one `Choice` give both characters in order, and Word's save splits them into
  two runs. Word's save rewrites each `Fallback` as the character in a `w:t`. An emoji written as plain text in a
  `w:t` stays plain text in Word's save (REQ-601's NOTE).
- **symex5** (docx4j, 22 December 2026): in Word's save of a deleted emoji, the `Fallback`'s text is `w:delText`,
  also in a `w:del` inside a `w:ins`. In a `w:moveFrom` it stays `w:t`.
- **core-ts-emoji** (this CR's phase 0, section 4.1).

## 2. What this package does today

Measured on 22 December 2026 at `42c7b8c`, by both load routes (kept, and `mcePreprocess: true`). Word's column is
phase 0's unless it says otherwise.

| Where | What it gives | Word's |
|---|---|---|
| The text model (`Texts.of`, `PlainText`, Markdown) on symex1's `s03` save | `A[]` | `A[😀]` (Word's text save) |
| `Paragraph.text`, `Body.text` on `[😀]` | `[]` | `[12]` |
| `search('😀')` over a `w16se:symEx` emoji | no hit | no hit |
| The load pass, on symex1's `s03` save | 7 `mce.branches_differ` | nothing (REQ-307) |
| A tracked change's text: an inserted, deleted or moved emoji | `""` | the emoji (docx4j `2238db2f2`); Office JS `12` (`e05`) |
| Two insertions either side of an untracked emoji | one change, `ab` | two changes (docx4j `2238db2f2`) |
| `rejectAllRevisions` of Word's deleted emoji | its `Fallback` left `w:delText` | `w:t` (`e08`) |
| `Range.delete` over `[😀]`, tracking off | the emoji left in place | the paragraph emptied (`e04`) |
| The same, tracking on | the emoji left in place, untracked | the three runs in one `w:del`, the `Fallback` `w:delText` (`e05`) |
| A tracked delete of a kept run-level branch | only the selected branch's `w:t` renamed | the `Fallback`'s too, for an emoji (`e05`, symex5) |
| `font.bold` over `[😀]` | the emoji's run not bold | all three runs bold (`e12`) |
| `insertText('😀')`, tracking off | a plain `w:t`, joined to the run before | a plain `w:t` in a run of its own, no properties (`e10`) |

A hidden run in the emoji's place is deleted and formatted, so the gap is the emoji's alone. A `w16se:symEx` that is a
run's own child, with no `mc:AlternateContent` (a program's form), is read as nothing here. Word reads it as the emoji
and saves it in its own form (`e02`), and docx4j and python read it too. Neither the text suite nor any fixture holds a
`w16se:symEx`, so no golden moves.

## 3. The change

### 3.1 The character

One function gives a `w16se:symEx`'s character, as REQ-601 and WD 0.105 have it:
- `w16se:char` is hex in either case, with leading zeros allowed;
- the value gives nothing where it is missing, empty, not hex, a surrogate (D800 to DFFF) or past 10FFFF;
- a private-use value is given as it is, whatever `w16se:font` names.

Under `symbols: unicode` a symbol font's would map as a `w:sym`, but this package refuses that option, as docx4j does,
so nothing follows from it here. The objects package binds `w16se:symEx` (`org_docx4j_w15symex`), so the function
reads the typed element. A `w16se:symEx` reached as DOM is read the same way.

### 3.2 The text model

The `Extractor` reads a `w16se:symEx` where it reads a `w:sym` (`Extractor.mts`'s `case 'sym'`), in a branch or as a
run's own child. The plain text and the Markdown follow. The inspector's text kinds read the same items, and docx4j's
inspector classes don't read `symEx` (none at `d9ed3e000`), so this CR leaves the inspector as it is.

### 3.3 The load pass

`textOfBranch` (`src/opc/mce/preprocessor.mts`) counts a `w16se:symEx`'s character, as REQ-307 does since WD 0.104. In
Word's own form the `Choice`'s character is the `Fallback`'s text, so nothing warns. A `Fallback` holding other text
still warns, as docx4j's does. D4 is about the rule beside it.

### 3.4 The Office JS readers (D1)

`officeItemText` (`tree.mts`) gives a `w16se:symEx` Office JS's text, `12` for each one, as it gives a `w:sym` `(`
(CR-012 phase 4, check 48b). The emoji then takes its place in `Paragraph.text`, `Body.text`, ranges and every offset,
each offset the one Word counts. `search('😀')` finds a plain-text emoji and not this one, as Word's does. What a
search for `1`, `2` or `12` finds there was D7. D7's round answered it (section 4.2): a hit never starts or ends strictly
inside an emoji's text, so `12` finds a single-code emoji whole, and `1`, `2`, `21` and a two-code emoji's half find
nothing. Every kind of query follows the rule: plain, wildcards, a regular expression, `^p` across marks and
`Range.search`. `replaceText` does too.

### 3.5 Tracked changes

The listings' `itemText` (`tree.mts`) reads the character, as docx4j's `Trees.itemText` does since `2238db2f2`. A change's
text is the emoji, and an emoji outside a change keeps the changes on either side apart. `TrackedChange.text` already
reads this package's own characters (`characters: 'textOf'`), held to docx4j's revisions goldens, not Office JS's, so it
reads `😀` where Office JS's reads `12`.

### 3.6 The writers

**An emoji is one item (D2).** A run-level `mc:AlternateContent` whose selected branch is an emoji is one segment, as
`w:sym` is one item. The writers take it whole or leave it whole: a delete over it removes the run's element, and a
format over it formats the run, as Word's `e04`, `e05` and `e12` do. Python takes its emoji the same way.

**A deletion renames every branch (D3).** `renameIn` (`tracking.mts`) renames inside every branch of a run-level
`mc:AlternateContent`, not only the selected one, as docx4j's `d9ed3e000` does. So a tracked delete writes Word's
`w:delText` in the `Fallback` (`e05`), and Reject All writes `w:t` back (`e08`). A move's halves are not renamed, so a
`w:moveFrom` keeps `w:t`, as Word's save does. This revises CR-012 section 12.2's rule, the editor's ED-009 section 3.6: "a
deletion of a branch's text writes the selected branch's `w:delText` and keeps the other branches as they were".

**Inserting an emoji (D5)** writes plain text, as today and as Word's `e10` does.

## 4. Phase 0: the Office JS round `core-ts-emoji`

Jason, 22 December 2026: "The emoji port: Run a short Office JS round then write the CR". Through the portfolio's Word
bridge, the `check` verb with `formats: ["docx"]`, as CR-038's rounds were. `test/emoji/build.mjs` writes the three
templates and every job's script byte for byte in any time zone:
- `em-read.docx`, paragraphs 1 to 6:
  1. Word's form, `[😀]`;
  2. two codes in one `Choice`, `[👍🏽]`;
  3. a `Fallback` holding other text (`#`);
  4. two emoji in one paragraph, `a😀b😀c`;
  5. an emoji as plain `w:t` in a Segoe UI Emoji run;
  6. an empty `[]` for the inserts.
- `em-bare.docx`: a `w16se:symEx` as a run's own child.
- `em-tracked.docx`, paragraphs 1 to 6:
  1. an inserted emoji;
  2. a deleted one with its `Fallback` as `w:delText` (Word's);
  3. a deleted one with its `Fallback` as `w:t`;
  4. and 5. a moved one;
  6. two insertions either side of an untracked one.

Every job reads the body: its text, each paragraph's text and code points, `search` for the emoji, the range from `[`
to `]` in paragraph 1, its font, the tracked changes, and each paragraph's XML from `getOoxml()`. A job with a write
reads it again after the write, and Word saves the copy.

| Job | Template | Write |
|---|---|---|
| `e01-read` | `em-read` | none |
| `e02-bare` | `em-bare` | none |
| `e03-tracked` | `em-tracked` | none |
| `e04-delete` | `em-read` | the range `[😀]` deleted, tracking off |
| `e05-delete-tracked` | `em-read` | the same, tracking on |
| `e06-delete-emoji-tracked` | `em-read` | `search('😀')`'s first range in paragraph 1 deleted, tracking on |
| `e07-replace-emoji` | `em-read` | `search('😀')`'s first range in paragraph 1 replaced by `x` |
| `e08-reject-all` | `em-tracked` | Reject All |
| `e09-accept-all` | `em-tracked` | Accept All |
| `e10-insert` | `em-read` | `insertText('😀')` after `[` in paragraph 6, tracking off |
| `e11-insert-tracked` | `em-read` | the same, tracking on |
| `e12-bold-span` | `em-read` | the range `[😀]` made bold |

### 4.1 Phase 0's results

The round ran on 22 December 2026, 15:14:37 to 15:20:16 AEDT, on Word 16.0.20326.20440, bridge `958f35f` (to-vm 1067,
the VM's go 949). There were 12 jobs between the controls `cem-mu-control-a` and `-b`, and all 14 opened silently with no
dialogs. `test/emoji/results/` holds each job's report (`check-result.json`), Word's save and the trimmed `result.json`,
under a SHA-1 manifest that also records each input's and script's SHA-1 as the build writes them.

**What Office JS reads** (`e01`, `e02`, `e03`):
- Each `w16se:symEx` reads as the two characters `1` and `2`:
  - `[😀]` reads `[12]`, the range from `[` to `]` too;
  - `[👍🏽]`'s two codes read `[1212]`;
  - `a😀b😀c` reads `a12b12c`;
  - the `Fallback` holding `#` reads `[12]`, so Office JS reads the `Choice`.
- The plain `w:t` emoji reads as itself, U+1F600, two UTF-16 units.
- `search('😀')` finds only the plain-text emoji, and its font reads Segoe UI Emoji. `search('👍🏽')` and `search('#')`
  find nothing. A wildcard `\[?\]` finds only `[😀]` in plain text, so `12` is not one character to a wildcard.
- The bare `w16se:symEx` (`e02`) opened silently and reads `[12]`. Word's save writes it in Word's own form: a
  `Choice` holding the `w16se:symEx`, a `Fallback` `w:t` of the emoji, and a `w:rPr` element whose `Choice` is empty.
- In `em-tracked`, every paragraph reads `[12]` (deleted ones too, the bridge's view showing markup), and the sixth
  `[a12b]`. Listing the tracked changes fails with `GeneralException` at `TrackedChange.type`, in every job on that
  template, so Office JS's text for these changes isn't measured. A change Word made itself lists (`e05`). Word's save
  keeps all seven revisions, and writes paragraph 3's `Fallback` `w:t` as `w:delText`, as paragraph 2's.

**What Word's writes give:**
- `e04`, the range deleted with tracking off: the emoji goes with the brackets, and the save holds an empty `w:p`.
- `e05`, the same with tracking on: one change, `Deleted`, text `[12]`. The save's one `w:del` holds the three runs,
  `[` and `]` as `w:delText`, and the emoji's `Fallback` as `w:delText`, its `Choice` and its `w:rPr` element as they were.
- `e06` and `e07` did nothing: `search('😀')` found no emoji in paragraph 1, so the script stopped with its own error and
  Word saved the template unchanged. Deleting or replacing an emoji alone is not measured.
- `e08`, Reject All: the inserted emoji and the inserted `a` and `b` go. Both deleted emoji come back with a `w:t`
  `Fallback`, the `w:moveFrom`'s emoji stays (`w:t`), and the `w:moveTo`'s goes.
- `e09`, Accept All: the inserted emoji stays, both deleted ones and the `w:moveFrom`'s go, and the `w:moveTo`'s stays.
- `e10`, `insertText('😀')` with tracking off: a plain `w:t` of U+1F600 in a run of its own, with no `w:rPr`. No
  `w16se:symEx`, and Office JS reads it back as the emoji.
- `e11`, the same with tracking on: a `w:ins` around that run, whose `w:rPr` holds a `w:rPrChange` with Segoe UI
  Emoji's `w:rFonts` as the old properties. Office JS lists one change, `Added`, text `😀`.
- `e12`, bold over `[😀]`: `w:b` on all three runs, the emoji's after its `w:rPr` element.

### 4.2 D7's round `core-ts-emoji-search`

Phase 1's first step (D7 (a); Jason: "implement CR-040", 22 December 2026). It ran on 22 December 2026, 16:37:14 to
16:39:59 AEDT, on Word 16.0.20326.20440, bridge `958f35f` (the VM's go 953). There were 3 jobs between the controls
`ces-mu-control-a` and `-b`, and all 5 opened silently. `test/emoji/build-search.mjs` writes every script byte for
byte; the input is phase 0's `em-read.docx`, the same bytes. `test/emoji/results-search/` holds each job's report,
Word's save and the trimmed `result.json`, under a SHA-1 manifest.

Every job reads `search('12')`, `search('1')`, `search('2')` and `search('21')` over the body. Then it deletes every hit
of its own query in paragraph 1, `[😀]` in Word's form, with tracking off:

| Job | Query | Hits in paragraph 1 | Word's save |
|---|---|---|---|
| `s01-search-12` | `12` | 1 | the emoji's run gone whole, its `w:rPr` element with it; the paragraph reads `[]` |
| `s02-search-1` | `1` | 0 | the template's |
| `s03-search-2` | `2` | 0 | the template's |

Before any write, in every job, `search('12')` finds four hits, each in Segoe UI Emoji: paragraph 1's `[12]`, paragraph
3's `[12]` (the `#` Fallback), and both in `a12b12c`. It finds none in paragraph 2's `[1212]`, the one `Choice`
holding two `w16se:symEx`. `1`, `2` and `21` find nothing anywhere. So an emoji is atomic to the search: a hit may take
the element's text whole and never cuts it. `1212` and `[12]` are not measured; the rule predicts a match.

## 5. Decisions

Decided as recommended, 22 December 2026 (Jason: "CR-040's decisions as recommended; commit"): D1 (a), D2 (a),
D3 (a), D4 (a), D5 (a) and D7 (a). D6 is settled by `e12`.

- **D1, the emoji's text in the Office JS readers.**
  - (a) Office JS's own, `12` for each `w16se:symEx`, as `w:sym`'s `(` (CR-012 phase 4: Jason decided `Paragraph.text`
    follows Office JS "all of it", and a reader that wants the character has the text model).
  - (b) The emoji's character, a recorded departure from Office JS.

  **Decided (a), as recommended.** It keeps every offset the one Word counts. Under (b), an offset differs from Word's wherever the
  character isn't two UTF-16 units long, as for a BMP emoji such as U+2764: the round tried only emoji outside the BMP,
  each `12`. And `search('😀')` would find what Word's doesn't. The cost is that `Paragraph.text` shows `12`
  where a person sees an emoji, as it shows `(` for a symbol today.
- **D2, one item for the writers.**
  - (a) A run-level `mc:AlternateContent` whose selected branch is an emoji is one segment, taken or left whole. Under
    D1 (a) it is two units, and a span holding either of them takes it whole.
  - (b) The `w16se:symEx` alone is the item, so a delete removes it from the `Choice` and leaves the `Fallback`'s text.

  **Decided (a), as recommended.** Word deletes and formats the run whole (`e04`, `e05`, `e12`), and python takes it so. (b) leaves
  Word's file reading as nothing while every reader of the `Fallback` still sees the emoji. Word's answer for a range
  ending between the `1` and the `2` is not measured, and Office JS gives no way to make one but `search` (D7).
- **D3, renaming in every branch.**
  - (a) A deletion and its rejection rename inside every branch of a run-level `mc:AlternateContent`, as docx4j's
    `d9ed3e000` does and as Word's saves have it (`e05`, `e08`, symex5). This revises CR-012 section 12.2's rule, the
    editor's ED-009 section 3.6.
  - (b) Only where the element is an emoji's.

  **Decided (a), as recommended,** as docx4j's. A non-emoji branch's form under deletion is not measured. Word rewrites every
  `Fallback` from its `Choice` where it edits the shape or the document holds an `altChunk` (CR-021 section 8.5), so the
  `Fallback` is a copy, and a deleted copy is `w:delText`. The editor is told before the build.
- **D4, `mce.branches_differ` beside the emoji.**
  - (a) Keep CR-010's rule. With section 3.3, Word's emoji raises nothing, and a `Choice` with no text beside a
    `Fallback` with text still warns.
  - (b) Also align to REQ-307's "both hold text", which would silence that case too.

  **Decided (a), as recommended.** The symEx mapping alone ends the emoji's warning, as python showed (22 December 2026). (b)
  changes a rule unrelated to the emoji, and the portfolio offered a corpus count before deciding it.
- **D5, inserting an emoji.**
  - (a) Plain text, as today. Word's `insertText` writes the same (`e10`), with no `w16se:symEx`, and Word keeps it
    (symex1).
  - (b) Word's emoji form, as Word's own typing writes it.

  **Decided (a), as recommended.** Under tracking, a plain `w:ins` as today, without the `w:rPrChange` Word's `e11` adds: that
  records a change from the emoji font to none, which the inserted text never had.
- **D6, formatting a span holding an emoji: settled by `e12`.** The emoji's run is formatted as any run, which D2 (a)
  gives.
- **D7, `search` for `1`, `2` or `12` over an emoji under D1 (a).**
  - (a) A short Office JS round first: `search('12')`, `search('1')` and `search('2')` on `[😀]`, and a delete of each hit,
    as phase 1's first step.
  - (b) Build without it: the emoji's two units are text like any other, so such a search finds them, and D2 (a)
    takes the whole emoji when a hit is written to.
  - (c) An emoji is a stop to a plain search, as a picture is: never matched, never matched across.

  **Decided (a), as recommended.** The round is three jobs. Without it, `replaceText('1', …)` here could rewrite an emoji that
  Word's leaves alone, or the reverse.

## 6. Tests and phases

- **Phase 0:** done (section 4.1). `test/emoji/build.mjs` and `test/emoji/results/`, with a SHA-1 manifest.
- **Phase 1:** implemented (section 6.1). D7's round first (section 4.2), then sections 3.1 to 3.6 as decided:
  - docx4j's `TrackedChangesEmojiTest` mirrored;
  - the symex1 and `mc-rpr` Word saves read by the text model and held to Word's text saves;
  - the load pass silent on Word's form;
  - each phase 0 job's own script run through the Word shim on the job's own input, held to Word's report, and the
    writes to Word's saves, what differs pinned (`e03`'s failing listing, `e11`'s `w:rPrChange`).

### 6.1 Phase 1, as built

Built and committed 22 December 2026.

- **The character** (section 3.1): `src/opc/mce/symEx.mts`, under `src/opc/` since the load pass uses it and `src/opc/`
  imports nothing from `src/model/`. `symExCharacter(code)` is docx4j's `Extractor.symExText`: `[0-9A-Fa-f]+`, leading
  zeros dropped, more than six digits, a surrogate or past 10FFFF none. `symExText(symEx)` reads a typed element's,
  `isSymEx(item)` tells one, `W16SE_NS` is the namespace. All are exported from `./opc` and `.`. `Texts.symExText` is
  docx4j's public name.
- **The text model** (section 3.2): `Extractor.runItem`'s `case 'symEx'`, beside `w:sym`, in a branch or as a run's own
  child, the resolving load's form. `branchText`, REQ-307's comparison, counts it, as docx4j's `normalized` does.
- **The load pass** (section 3.3): `textOfBranch` counts a DOM `w16se:symEx`. On symex1's `s03`, Word's save now raises
  nothing, by both routes, where HEAD raised seven. The source raises six, as docx4j's does. `em-read`'s `#` Fallback
  raises one.
- **The Office JS readers** (section 3.4): `officeItemText` gives a `w16se:symEx` `SYMEX_OFFICE_TEXT`, `12`. A run-level
  `mc:AlternateContent` whose selected branch holds one (`emojiBranchOf`: every item typed, none drawn) is one segment,
  the element's own, its text the branch's (D2 (a)). `segmentsOf` no longer steps into such a branch. Both are exported
  from `./model`.
- **`officeOffset`** (the editor's question, 22 December 2026): the text model reads each `w16se:symEx`, and the
  content API the element, so `officeSpans` gives each `w16se:symEx` in an emoji's branch a span of its own, `12` long.
  A run's `officeOffset` is then set where the character is as long, as CR-012 section 4.4 sets `w:sym`'s: every emoji
  outside the BMP, whose run then joins its neighbours. A BMP emoji (U+2764) is one unit against two, so its run has no
  offset and stands alone, and a caller mapping a hit through it gets no span rather than a wrong one.
- **Search** (D7, section 4.2): `officeMatches` and `wildcardMatchesAcross` (`search.mts`) drop a hit whose start or
  end falls strictly inside an emoji's segment. A resolving load writes a two-code `Choice`'s codes as two elements of
  the run, each its own `12`, so `12` finds two hits in `[1212]` there. Word's save writes the two codes as two
  elements too (symex1); whether Word's search then finds them is not measured.
- **Tracked changes** (section 3.5): `itemText` (`tree.mts`), the listings' and `TrackedChange.text`'s characters,
  reads a `w16se:symEx` as its character and a run-level `mc:AlternateContent` as its selected branch's text, undefined
  where that holds none, as docx4j's `Trees.itemText`. So the change's text is the emoji and Lister's break fires. No
  revisions golden moved: none of the 96 fixtures holds a run-level element in a change.
- **The writers** (section 3.6): D2 (a) needs nothing else. The emoji's segment is not editable and its owner is the
  run's content, so a delete splices the element out, `isolate` splits the run around it, and a format formats that
  run. `renameIn` (`tracking.mts`) renames in every `Choice` and the `Fallback` (D3 (a)), a branch's DOM left alone. That
  covers every route through `toDeletedText` and `toRestoredText`: a tracked delete, Reject, and a move half made plain.
  A `w:moveFrom` rejected keeps its `w:t`. `kept-branches.test.mjs`'s ED-009 case now expects the Fallback's
  `w:delText`.
- **The shim** gains `TrackedChangeCollection.acceptAll` and `rejectAll` (WordApi 1.6), each change's own `accept()` or
  `reject()` in document order, listed in `supported.mts` beside the shim's own members. `e08` and `e09` run through it.

`test/emoji.test.mjs` (47 tests) holds:
- the character's rules;
- symex1's three sources and Word's saves by the text model, by both routes, against Word's text saves, with the load
  pass's and the text model's warnings;
- `Paragraph.text` and `Body.text` on both templates by both routes, and the `officeOffset` rule;
- D7's rule by every kind of query, and `replaceText`;
- docx4j's `TrackedChangesEmojiTest`, mirrored. Its `aStruckEmojiBecomesDeletedText` is ManualRedline's, which this
  package doesn't have (CR-019); a tracked delete through the content API stands in.
- every job of both rounds run through the Word shim on its own input, held to Word's report with every difference
  pinned, and the save after it held to Word's save paragraph by paragraph.

The pins:
- **The bridge's view.** Its Word shows all markup, so Office JS reads deleted text (`e03`, `e05`, `e08`, `e09`).
- **Office JS's listing.** It fails on `em-tracked` (`e03`, `e08`, `e09`).
- **D1.** A tracked change's text is the character here and `12` in Office JS (`e05`).
- **The shim's author.**
- **`Font.name` on `createPackage()`'s runs.** It reads `""` where Word reads Aptos. HEAD reads the same, so it isn't the
  emoji's; it is CR-039's ground.
- **`getFirst()`'s error.** It is raised a level higher (`e04`).
- **Word's normalising of what it opened,** in paragraphs no write touched. Word splits a two-code `Choice`, rewrites
  a Fallback from its `Choice`, writes the bare form in its own, and writes a deleted emoji's `w:t` Fallback as
  `w:delText`.
- **D5's run boundaries and `e11`'s `w:rPrChange`.** Word puts an inserted emoji in a run of its own; this package
  extends the `w:t` before it.

Full suite 2,364 of 2,364 on Node 24 at 4 workers (the portfolio's slot), typecheck clean.

### 6.2 A range's edge and an insertion point inside an emoji

Ordered 22 December 2026 (Jason: "yes to both", to "Adopt python's two rules?"), after docx4j-python asked whether core-ts
agrees with two choices of its own that no round measures. Office JS has no range that starts or ends inside an emoji:
its search is atomic (D7), and it makes no range from offsets. This package does: `new Range(paragraph, start, end)`
takes any offsets, and the editor makes ranges from the text model's offsets. At `5458739` such a range read half an
emoji, and two writes went wrong:

| On `em-read`'s `[12]` | At `5458739` | Now |
|---|---|---|
| `new Range(p, 2, 3).text` | `2` | `12`: the range is `[1, 3)` |
| `new Range(p, 2, 3).delete()` | `[]` | `[]` |
| `new Range(p, 2, 3).insertText('X', 'Replace')` | `[]X`: the text put at offset 2 after the emoji went | `[X]` |
| `new Range(p, 2, 2).insertText('X', 'Start')` | `[12X]`, the returned range `[2, 3)` reading `2` | `InvalidArgument` |
| the same at `'After'` | `[X12]` | `InvalidArgument` |
| `p.splice(2, 3, 'X')` | `[]X`, as `Replace` | `[X]`, the returned range `[1, 2)` |
| `p.splice(2, 4, 'X')` | `[X`, the returned range `[2, 3)` reading nothing | `[X`, the returned range `[1, 2)` reading `X` |

docx4j-python's rules (its CR-042, `d1306cd`), now this package's:

- **A range's edge inside an emoji widens to take it whole.** `Range`'s constructor moves a start inside an emoji's `12`
  (`1212` for a two-code Choice kept whole) to the emoji's start, and an end inside one to its end, each in its own
  paragraph (`Paragraph.emojiAt`, over `emojiAround`, the rule `search` uses since phase 1). A range made with width
  never has an edge inside one, so its reads read the emoji whole and its writes take it whole (D2) and land where it
  stood. A paragraph holding no `w16se:symEx` is answered by a walk that resolves nothing (`holdsSymEx`). The paragraph's
  span primitives, `Paragraph.splice` (every text write's) and `splitRunsAround`, widen a span given them the same way,
  as docx4j-python's `splice` does, so a caller passing them offsets never cuts an emoji either.
- **An insertion point inside an emoji is refused, before anything changes.** A collapsed range inside one is left as it
  is; a write there (`insertText` of any text at any location, `text =`, `insertParagraph`, `insertOoxml`,
  `insertComment`, `insertContentControl`) throws `InvalidArgument`, Office JS's code for an argument it won't take, as
  do `Paragraph.splitAt` and `insertItemsAt` at such an offset and the text writers' own primitive
  (`Paragraph.assertOutsideEmoji`). docx4j-python refuses with its own code, `range.cuts_emoji`. Word has no measured
  answer here, since Office JS can't make such a point, so each engine uses its own code, as for an equation
  (`range.cuts_equation` there, `NotSupportedError` here). An empty write there changes nothing and is not refused.

An equation, the other segment of several characters that is one item, keeps its own rule: an edit whose edge cuts it is
refused with `NotSupportedError` (CR-012 phase 4), not widened.

`test/emoji.test.mjs` gains four tests: the widening by both load routes and in the bare form, across paragraphs and in
a two-code Choice (one `1212` kept, two `12` resolved); the writes over a widened range; the paragraph's span
primitives, tracked and not; and every insertion refused, tracked too, with the places either side of the emoji taken.
Each fails at `5458739`.

docx4j-python's probe of `c30d1d6` found three differences from this section as first built: it widened at a write, so
its reads cut; it refused an empty `insert_text` at a point inside an emoji; and it refused a font write there. It aligned
all three with this section at `9fcf61e` (its CR-042 section 10.6, `78b84ef` and `cb559d8`; Jason's word in its session,
22 December 2026). One difference is left, and aligning it is Jason's call:
- **A run split at an offset inside an emoji.** docx4j-python's `Paragraph.split_at` moves the offset to the emoji's start
  or end, as it moves one inside a grapheme cluster, and returns the offset it used. `Paragraph.splitAt` here refuses it,
  `InvalidArgument`: it returns nothing, so a split moved elsewhere would break its promise, that `[offset, ...)` begins a
  run, without the caller knowing.

Full suite 2,368 of 2,368 on Node 24 at 4 workers (the portfolio's slot), typecheck clean.

## 7. Sources

- WD 0.104 and 0.105, `docs/text_extraction_specification_wd.md` in the portfolio: REQ-601, REQ-307 and their NOTEs.
- docx4j `e84af0b92`, `2238db2f2` and `d9ed3e000`, and docx4j-76's message of 22 December 2026 (the round `symex5`,
  results in its scratch archive).
- docx4j-python `af97529` and its follow-up on `mce.branches_differ` (22 December 2026, through the portfolio).
- CR-034 section 8: the four gaps and Jason's word folding them in.
- `test/emoji/results/`: this CR's round, copied from `~/claude-scratch-archive/core-ts/emoji-results/`.
- `test/emoji/results-search/`: D7's round, copied from `~/claude-scratch-archive/core-ts/emoji-search-results/`.
