# CR-034: `mc:AlternateContent` in run properties, resolved at load as Word reads it

**Status:** Proposed 2026-11-28, docs only. D1 decided by Jason the same day, through the portfolio session: "§7.18 option
(a), like docx4j" (the text extraction paper's section 7.18, uncommitted). D6 is to be measured (Jason: "CR-034: D6.
CR-091.2's two unmeasured choices: measure them", 20 December 2026). Word check 86 (sections 2.1 and 2.2) ran that
day: Word reads both shapes as D6 (a) has them, in every position. It also found that this package's resolving load
decides a nested element's `Requires` after its outer element's declarations are gone. D2 to D5 are decided as
recommended (Jason: "CR-034 D2 to D5 as recommended", 20 December 2026). Phase 1 is implemented, 20 December 2026
(section 10), following docx4j CR-091 phase 3 (`8dc4f5b03`). Phase 2, the hand-off, followed the same day (section 11).
Both released in 0.10.0 (2027-01-02).

**Counterparts:**
- docx4j's CR-091, the reference: accepted 2026-11-28, its phase 1 built and uncommitted in docx4j's working tree; its phase 3
  (`8dc4f5b03`, 20 December 2026, its section 10.2) reads a branch's repeats as check 86 and its round reparts-w1 measured.
- Its phase 2 hands off its decisions and its two unmeasured choices (D6 here).
- The paper's section 7.18 and WD 0.105's NOTE under REQ-302.
- docx4j-python, under the same ruling.
- The objects package, for D5.

## 0. Summary

Word writes an `mc:AlternateContent` inside `w:rPr` on every run holding an emoji: the run's `w:rFonts` twice, in a Choice
requiring `w16se` and in a Fallback. Word reads such an element in any run-properties container, for any property, by REQ-302's
rule: the first Choice whose namespaces it understands, else the Fallback.

The objects package's `w:rPr` has no place for the element, so a load here skips it (`part.skipped`). The readers then read
neither branch: hidden text shows, capitals and fonts are lost. An edited save of the part is refused, because CR-025 classes
the skipped element as lost. So today **an edited save of any Word 365 document holding an emoji is refused at the defaults**.

Proposed: a DOM pass, run on every read before the objects are made, replaces each `mc:AlternateContent` whose parent is a
`w:rPr` by the children of the branch REQ-302 selects. Every reader then meets plain properties. A property given both plainly
and in the branch reads as the later one, as Word reads it. A save writes the selected branch plainly, as Word's save does.

`w:rPr` becomes the one place this package resolves at the default load. CR-010 phase 4's keep-at-load stands everywhere else.

## 1. What happens today

Measured 2026-11-28 on core-ts 924fa0b over objects 0.9.1:
- the portfolio's mcvanish1 files;
- docx4j CR-091's Word rounds symex1 to symex4, each source beside Word's save of it, from the bridge share (section 2);
- the scratch scripts named in section 7.

- **The default load (kept).** The runtime skips each element in a `w:rPr`, which its type doesn't admit. Each is a
  `part.skipped` warning (`mc:AlternateContent in w:rPr`) whose save class is lost (CR-025 D15: a shape nobody measured).
  mcvanish1's `mv01` has 13 in `document.xml` and 4 in `styles.xml`.
- **What the readers read.** No branch.
  - The text model, `Paragraph.text`, `Body.text`, `Font` and the `PropertyResolver` see only the properties outside the element.
  - mcvanish1 departs from Word on V1, V4, V5, C1, C4, K1 (under `small_caps: upper`), M1, S1, S3 and S4.
  - No warning reaches the text model.
- **A tracked change's original** (`w:rPrChange/w:rPr`), which the objects package holds as one list (`egrPrBase`). There the
  element is kept as an item that no reader reads, and a save writes it whole.
- **A save.**
  - An untouched save copies the parts as written.
  - After an edit (one paragraph added) the save throws `SaveLossException` (`save.content_lost`): `mv01` with 13, `mv02` with 2.
  - Word's own save of symex1's `s03-read-choice` (7 emoji runs, each with Word's `w16se` pair) gives the same, with 7.
- **`mcePreprocess: true`** resolves the element already, by the same rule (the resolving pass, which resolves every element).
  - Held to Word's saves (section 7), it gives Word's run properties on 227 of 228 facts.
  - The one left is Word dropping a `w:sz` from a style's tracked original. That is Word normalising the style, not the element
    (docx4j CR-091 section 2 records it so).
- **How often.** Of 2,692 word-processing files (this package's `test/` and docx4j-core-tests' resources; those that fail to
  load not counted), only docx4j's copies of mcvanish1 hold the element in a `w:rPr`. Word's own output holds it wherever there is an emoji.

## 2. What Word does

Word 16.0.20326.20318 on the bridge, 28 November 2026. Every file opened silently. Sources are on the share under
`bridge/portfolio/<job>/`, each beside Word's save (`*.word.docx`), its PDF and its text.

| Round | Where the element is | What Word reads |
|---|---|---|
| symex1 (`s01` to `s03`) | Word's own emoji run: `w:rFonts` in both branches, Choice `w16se` | The Choice. Word's save keeps its own pair |
| symex2 (`p01` to `p04`) | A paragraph mark's `w:rPr` (a numbered paragraph's label too), paragraph and character styles, `w:docDefaults`, a run's (`b`, `i`, `color`, `sz`) | The Choice for `w14`, the Fallback for an unknown `zz`. Word's save writes the branch's children plainly |
| symex3 (`q01` to `q03`) | A tracked change's original, `w:rPrChange/w:rPr`, on a run, a mark and a style | The same; the change kept, its original the branch, plainly |
| symex4 (`r01`) | A property both plain and in the element, before or after it (`rFonts`, `color`) | The later in document order |
| mcvanish1 (`mv01`, `mv02`) | `w:vanish`, `w:caps`, `w:smallCaps` in the element, in a run, a mark and styles | REQ-302: hidden text (REQ-507) and capitals (REQ-607) from the selected branch (the PDF) |

So Word reads the element as if it were replaced, where it stands, by the selected branch's children.

### 2.1 Check 86 (D6)

docx4j CR-091 built two shapes without a Word measurement (its section 10.1, items 4 and 5): an element nested in a
branch, resolved by the same rule, and a property a branch gives twice, merged as a repeated plain one (the later wins; a
`w:rFonts` merged). Check 86, the bridge round `core-ts-mc-rpr-nested-repeated`, measures both, with two neighbours: two
elements in one `w:rPr`, and a plain property beside a nested element.

- **The probes** (`test/mc-rpr/build.mjs`, the same bytes on every build): six packages, each with a styles part
  (`w:docDefaults`, Normal and the probe styles) and a settings part at compatibility mode 15. Each case is a labelled
  paragraph whose middle run carries it. The element is written as docx4j's symex2 probes wrote it: `mc`, `w14` and
  `zz` (`urn:zz`) declared on it, `w14` understood and `zz` not.
- **The colours name the branch:** red a plain property or an outer Choice, green an inner Choice, blue an inner
  Fallback, purple an outer Fallback, orange a third level's Fallback.
- **Every job is a save with no code:** docx, PDF and UTF-8 text. Word's save writes the selected branch's children
  plainly (symex2), so its run properties are what Word read; the PDF confirms them.

| Probe | Cases | What it asks |
|---|---|---|
| `86a-nested-select` | N1 to N6 | Which branch a nested element gives: under an outer Choice or an outer Fallback, its own Choice understood or not, a nested element selecting nothing (N5), three levels (N6) |
| `86b-nested-combine` | N7 to N11 | A nested element beside other properties: a plain property before it or after it in the branch (N7, N8), different properties at each level (N9), a plain property before or after the outer element (N10, N11) |
| `86c-nested-positions` | P1 to P3, M1 | N1 and N2's shapes in a paragraph style, a character style and a tracked original; a nested size in a mark |
| `86d-repeated` | R1 to R7 | A property twice in one branch: a colour in a Choice and in a Fallback, two `w:rFonts` with different attributes (merged or replaced, R3), a toggle on then off and off then on, a size, an underline |
| `86e-two-elements` | T1 to T3 | Two elements in one `w:rPr`, the same property or different ones |
| `86f-repeated-positions` | P4 to P6, M2 | R1 and R3's shapes in a paragraph style, a character style and a tracked original; a size twice in a mark |

`CASES` in the build gives each case's reading by docx4j CR-091's rule, as its section 10.1 describes it. That is D6 (a).

**docx4j's own answers** (docx4j-76, 20 December 2026): the six probes were loaded with docx4j 17.3.9's release jars on
ReferenceImpl, and the resolved properties were read from the marshalled parts. `McRunProperties` and `RepeatedChildren`
are unchanged at docx4j's head. Every case is as `CASES` gives it but two, where section 10.1 item 5's "merged" doesn't
happen. Both are what docx4j means to do, by its section 10's own record (docx4j-76's correction, the same day), and
neither is measured:
- **P5**, two `w:rFonts` in one branch in a character style: docx4j keeps only the later (`w:eastAsia` MS Mincho), so
  Courier New is lost. Its section 10 merges a `w:rFonts` "through RepeatedChildren in the main document part", a limit
  that is CR-079's: the styles part never merges a repeat, in a branch or not. R3, the same shape in a run, merges.
- **P6**, a colour twice in a branch in a tracked original: docx4j keeps both, red then green, in the original's list, and a
  save writes both. Its section 10 replaces each element "in place" in the two list forms, so the branch's children are
  spliced in and nothing merges them.

Where Word differs from docx4j, both docx4j CR-079 and CR-091 would move. docx4j-76 waits for Word's results.

### 2.2 Check 86's results

**The run:** 20 December 2026, 06:42:17 to 06:45:35 AEDT, Word 16.0.20326.20440 (Windows), bridge `958f35f`, to-vm
1034, the VM's go 917. All six jobs opened silently and completed, between the portfolio's two controls, which were
silent too. Every PDF is one page. The inputs were the built probes, byte for byte. Word's saves, PDFs and texts are in
`test/mc-rpr/check86/` with a SHA-1 manifest.

**Word opened every nested shape silently, and its saves hold no `mc:AlternateContent`.** Each element is resolved, and
its branch is written as plain properties. The PDFs agree with the saves where a run shows them: the colours, Courier New
in R3 and P5, R5 bold, and R6 at 8 pt.

**Word reads every case as `CASES` gives it, which is D6 (a), in every position.** Each case's reading in Word's save:
- **Nested (N1 to N11, P1 to P3, M1):** a nested element resolves by the same rule wherever it stands, in a Choice or a
  Fallback, three levels down too (N6). One that selects nothing gives nothing (N5), and the outer Fallback is not
  taken instead. Beside other properties, document order decides (N7, N8, N10, N11), and different properties at each
  level all apply (N9). The same holds in a paragraph style (P1), a character style (P2), a mark (M1: 24 pt) and a
  tracked original (P3).
- **Repeated (R1 to R7, P4 to P6, M2):** the later copy wins, in a Choice or a Fallback, for a colour, a toggle either
  way, a size and an underline. Two `w:rFonts` merge attribute by attribute (R3: Courier New, with `w:eastAsia` MS
  Mincho). The same holds in a paragraph style (P4), a character style (P5: merged), a mark (M2: 8 pt) and a tracked
  original (P6: one `w:color`, the later, green).
- **Two elements in one `w:rPr` (T1 to T3):** read in order, the later winning where they give the same property.

**docx4j** differs from Word in the two cases section 2.1 names. Each would need a change there:
- **P5:** Word merges two `w:rFonts` in the styles part, where docx4j keeps the later only (CR-079's main-part limit).
- **P6:** Word keeps one colour in a tracked original, where docx4j keeps both.

**This package today**, loading each probe with `mcePreprocess: true` (the resolving pass, which already resolves an
element in a `w:rPr`, section 1) and saving after `unmarshalAll`:
- **Repeated:** Word's answer in every case, P5's merge included (the objects package's CR-022 reading), except P6.
  The tracked original's list (`egrPrBase`) keeps both colours, as docx4j's does.
- **Nested:** wrong wherever the inner element's `Requires` prefix is declared only on the outer element, as these
  probes write it. The pass moves a branch's children out and then decides the inner element where it now stands, with
  the outer element's declarations gone. So `w14` no longer resolves, and the Fallback is taken: N1, N3 and N6 give
  blue or purple where Word gives green, N9 underlines where Word italicises, and M1 is 8 pt where Word's is 24. With
  `xmlns:w14` declared on the inner element too, N1 and N6 give Word's green. The pass already reads an `mc:Ignorable`
  list where it was written (`readInPlace`, CR-030); `Requires` needs the same. Word's own output declares its prefixes
  on the part's root, so it doesn't meet this; a file that declares them on the element does. docx4j doesn't have the
  defect on either path (docx4j-76, 20 December 2026, 17.3.9 in both load modes, each probe also sent through
  `mc-preprocessor.xslt` and a binder). The stylesheet leaves a nested element where it stands, so the outer element's
  declarations stay in scope, and the unmarshal listener resolves both. N1, N3, N6, N9 and M1 take Word's branch there.

**For phase 1**, section 3.1's pass, beyond what it said:
- it decides each nested element's `Requires` in the scope where the element was written, and the resolving load gets
  the same fix, since the two share `choiceUnderstood`;
- a property a branch gives twice in a tracked original is merged as in the other three positions, one copy, the later
  (P6).

## 3. Proposal

### 3.1 The pass

`resolveRunPropertiesAlternateContent(doc, partName)` goes in `src/opc/mce/`. It takes each `mc:AlternateContent` whose parent
is a `w:rPr` in the WordprocessingML namespace:
- **Which branch.** It takes the branch REQ-302 selects: the first `mc:Choice` whose `Requires` prefixes all resolve, by URI, to
  `UNDERSTOOD_NAMESPACES` (the existing `choiceUnderstood`), else the `mc:Fallback`.
- **Replacing it.** It replaces the element by that branch's children, in place.
- **A nested element.** It visits the moved children in turn, so an element nested in a branch resolves by the same rule (D6).
- **Nothing selected.** Where nothing is selected (Choices only, none understood), it removes the element with
  `mce.nothing_selected`, as REQ-305 and CR-029 have it for content.
- **A property then given twice.** Plainly and from the branch, or twice in a branch, it is read by the objects package's
  CR-022 reading (since 0.9.0: `wordOverwritten` as the runtime's `onOverwrittenElement`). That merges a repeated child of a
  `w:rPr`, the later winning, which is what symex4 measured. Section 7's trial confirms it on `r01`'s ten rows.

Every `w:rPr` is covered:
- a run's;
- a paragraph mark's;
- a style's;
- `w:docDefaults`';
- a numbering level's;
- `w:rPrChange`'s original;
- a mark's original;
- math's `w:rPr` in an `m:r`.

These are docx4j's four run-properties types (its D2).

### 3.2 Where it runs

`XmlPart.preprocessed`, first after `readRoot`, ahead of CR-026's and CR-021's passes and the package's hook. So it runs:
- on every read: `getContents`, the private reads, the text model's;
- by both load routes;
- in `isUnchangedSinceRead`'s re-read, which runs `preprocessed` too.

Also in `ooxml.mts`'s fragment route, beside CR-021's pass, so `insertOoxml` reads a fragment the same way.

### 3.3 Saving

- **A part read and then saved** writes the selected branch's children as plain properties, as Word's save does.
- **A part never read** is copied as written, the element kept.
- **The save gate.** Nothing goes to `part.skipped`, so CR-025's gate has nothing to refuse, and an edited save of a document
  with an emoji is written.
- **What such a save loses.** The branch not selected.
  - On Word's emoji pair the branches are the same, so nothing visible is lost.
  - Where a `w16se:symEx`'s font differs from the run's (symex1's `s03` F, Wingdings in an emoji run), a reader that doesn't
    understand `w16se` draws the Fallback's character in the run's font. Word reads the Choice and is unaffected (docx4j
    CR-091 section 3.4).

### 3.4 Unchanged

- CR-010 phase 4: every other `mc:AlternateContent` is kept at the default load.
- `mce.branches_differ`: a branch in a `w:rPr` holds no text.
- The readers, which read the resolved properties.
- `mcePreprocess: true`, which resolved these already and now meets none.

## 4. Decisions

- **D1. Resolve at the default load.** *Decided* (Jason, 2026-11-28: "§7.18 option (a), like docx4j"). The other options were:
  - (b) a typed place for the element in `w:rPr` in the objects package, readers selecting and a save keeping both;
  - (c) a text-model warning only.
- **D2. Which elements.**
  - (a) Every `mc:AlternateContent` whose parent is a `w:rPr`, in any part (section 3.1's list).
  - (b) A run's and a mark's only.
  - **Recommended:** (a). Word reads it in all of them (symex2, symex3), and it is docx4j's D2.
  - **Decided (a)** (Jason, 20 December 2026: "CR-034 D2 to D5 as recommended").
- **D3. Where in the read.**
  - (a) First of the DOM passes in `XmlPart.preprocessed`, on every read (section 3.2).
  - (b) Inside the package's MCE hook.
  - **Recommended:** (a). It is a reading of the file, as CR-021's is, so it shouldn't depend on which hook a package set.
    Under (b) the re-read and the fragment route would have to remember it.
  - **Decided (a)** (20 December 2026).
- **D4. Said, or silent.**
  - (a) Silent, as docx4j and as Word.
  - (b) A part warning naming each element resolved.
  - **Recommended:** (a). Every reader reads what Word reads, and Word's save does the same. A save of a part that holds one
    is no different from Word's save of it.
  - **Decided (a)** (20 December 2026).
- **D5. The objects package.** docx4j admits the element in `EG_RPrBase`, and its phase 2 offers the schema change to
  docx4j-generated-objects-ts.
  - (a) No change there for this CR: after a read no tree holds the element, so the model needn't admit it.
  - (b) The objects package mirrors docx4j's schema, and this package adds docx4j's D4, a `resolve` for an element built in
    memory, since a built one would be written by a marshal and read by nothing.
  - **Recommended:** (a) now. (b) if the objects package mirrors `wml.xsd` for its own reasons.
  - **Decided (a)** (20 December 2026), with the note below standing: (b)'s condition returns if the objects package's
    CR-025 regenerates with the element typed.
  - **2026-11-29:** it may do so. The objects package's CR-025 (proposed, uncommitted, for universal measures and a cell's
    `w:start` and `w:end`, this package's CR-035) regenerates from docx4j `3bd768f02`. Its session's dry run gives `RPr`
    and `ParaRPr` an `alternateContent` member and lets the tracked originals' `egrPrBase` admit it.

    Once that is released and raised to here, the default load keeps the element typed instead of skipping it, so section
    1's refused save goes away even before this CR's pass. The readers still read no branch of it. That would be (b)'s
    condition, and the `resolve` for an element built in memory would then be wanted.
- **D6. CR-091.2's two unmeasured choices.**
  - (a) As docx4j built them: an element nested in a branch resolved by the same rule; a property a branch gives twice merged as
    a repeated plain one (CR-022). Both are what section 3.1's pass gives with nothing added.
  - (b) Wait for a Word round.
  - **To be measured** (Jason, 20 December 2026: "CR-091.2's two unmeasured choices: measure them"): check 86 (section 2.1).
    Where Word agrees with (a), (a) stands. Where it doesn't, this CR follows Word and docx4j is told.
  - **Measured, 20 December 2026: (a), in every position** (section 2.2). Word resolves a nested element by the same rule
    and merges a repeated property, the later winning and a `w:rFonts` merged by attribute, in a run, a mark, both style
    kinds and a tracked original. Two places in this package need more than section 3.1's pass would give: a nested
    element's `Requires` decided where it was written, and the merge in a tracked original (P6). docx4j has been told of
    P5 and P6.

## 5. Tests

`test/mc-rpr/`, outside `fixtures/`, copied unedited from the bridge share with a SHA-1 manifest:
- mcvanish1's two files, with Word's saves and texts;
- symex1's `s01` to `s03`;
- symex2's `p01` to `p04`;
- symex3's `q01` to `q03`;
- symex4's `r01`;
- each source beside Word's save.

`mc-rpr.test.mjs` then covers:
- **Each source by both load routes**, held to Word's save read by the same rule, fact for fact. The facts are each run's own
  properties (aligned by character), each mark's, each tracked original, the probe styles' and `p03`'s `w:docDefaults`. Word's
  normalisation of a style's original is pinned as known.
- **mcvanish1's rows**, held to Word's PDF through the text model (hidden, capitals, small capitals under `upper`),
  `Paragraph.text` and `Body.text`.
- **Word's emoji file:** each emoji run's `w:rFonts` is Segoe UI Emoji; an edited save is written, not refused; no
  `part.skipped`.
- **An untouched save** byte for byte, the element kept.
- **An edited save** writes the selected branch plainly, no element left in any `w:rPr`.
- **`isUnchangedSinceRead`** agrees.
- **`insertOoxml`** with the element in a fragment's run.
- **Nothing selected:** removed, with `mce.nothing_selected`.
- **D6:** check 86's 29 cases (`test/mc-rpr/check86/`), each source by both load routes held to Word's save, fact for
  fact; N1, N3, N6, N9 and M1 with the inner element's prefixes declared only on the outer element, as check 86 wrote them.

Then the whole suite, and the 1,716-file save comparison of objects CR-024's verification. Every save but mcvanish1's is
expected byte for byte, since no other corpus file holds the shape.

## 6. Phases

- **Phase 0, the measurements:** Word's rounds (section 2), and this package's readings of them (sections 1 and 7), done;
  check 86 for D6 (sections 2.1 and 2.2), run 20 December 2026.
- **Phase 1, the pass and its tests:** D1 to D6 decided (20 December 2026). Section 3.1's pass with section 2.2's
  two additions (a nested element's `Requires` decided where it was written, shared with the resolving load; the merge
  in a tracked original), and section 5's tests: implemented 20 December 2026 (section 10).
- **Phase 2, the hand-off:** the editor, whose documents hold emoji, is told that an edited save of such a document is no
  longer refused. Done 20 December 2026 (section 11), with the objects package's follow-ups.

## 7. The trial (2026-11-28, scratch)

These scratch scripts are not committed:
- `rprmc/trial2.mjs` holds each source, read by both routes, to Word's save read by the same rule;
- `rprmc/corpus.mjs` gives the corpus count and the emoji save;
- `mcvanish/probe.mjs` gives mcvanish1 through the readers.

Over the fourteen sources, the kept route departs from Word's save on 43 facts. Today's resolving pass (`mcePreprocess: true`)
departs on 1 of 228, Word's normalisation of a style's original. The pass proposed is that rule confined to `w:rPr`, and run
on every load.

## 8. Not in scope

- The element in `w:pPr`, `w:tblPr`, `w:trPr`, `w:tcPr`, `w:sectPr` and the like: not measured (docx4j CR-091 section 8).
- Reading `w16se:symEx` as text: WD 0.104's REQ-601, not yet built here; CR-040 proposes the port (22 December 2026). On 22 December 2026 this package was checked
  against docx4j's two fixes to its tracked changes (`2238db2f2` and `d9ed3e000`, on `VERSION_17_3_10`). The check found
  four more gaps, all of them for the emoji port when it is ordered (Jason: "fold all four into the emoji port",
  2026-12-22):
  1. A tracked change's text reads an emoji as nothing, by both load routes. An inserted, deleted or moved emoji's change
     reads `""`, and an emoji that isn't tracked doesn't keep two changes apart: two insertions around one are listed as
     one change, `ab`.
  2. `rejectAllRevisions` leaves a deleted emoji's Fallback as `w:delText`. An emoji that isn't tracked has its Fallback
     as `w:t` (symex5's E0).
  3. `Range.delete` over a span holding an emoji leaves the emoji in place and untracked, with tracking off and on. A
     tracked `Paragraph.delete` leaves it outside the `w:del`. The cause is the readers, which give the emoji no
     segment; a hidden run in the same place is deleted.
  4. A tracked delete of a kept run-level branch renames only the selected branch's `w:t`. In Word's save of a deleted
     emoji, the Fallback's text is `w:delText` too (docx4j's round symex5). A branch that isn't an emoji's is not
     measured.
- The load pass's `mce.branches_differ` comparing an empty branch: CR-010's rule, put to Jason separately with WD 0.104.

## 9. Sources

- docx4j's `docs/developer/change-requests/CR-091-mc-alternate-content-in-run-properties.md`: uncommitted, read on 2026-11-28.
- The bridge share's `bridge/portfolio/` rounds named in section 2.
- CR-010 (keep at load), CR-022 in the objects package (a repeated child), CR-025 (the save gate), CR-029 (nothing selected).

## 10. Phase 1 record, 20 December 2026

**The pass.** `resolveRunPropertiesAlternateContent(doc, partName?)` in `src/opc/mce/runProperties.mts`, exported from `./opc`.
- **Where:** first in `XmlPart.preprocessed`, after `readRoot` and ahead of CR-026's and CR-021's passes and the package's
  hook (D3). So it runs on every read, by both load routes, in the private reads and in `isUnchangedSinceRead`'s re-read.
  Also first on `insertOoxml`'s fragment route; the flat OPC route loads a package, whose parts read as any.
- **What:** each `mc:AlternateContent` whose parent is a `w:rPr` in WordprocessingML's namespace, in any part whose root
  is WordprocessingML's (D2). That covers a run's, a mark's, a style's, `w:docDefaults`', a level's, a control's
  (`w:sdtPr`), a tracked original's and a math run's, and those in every branch of an element elsewhere, which the
  default load keeps and reads. It is replaced, where it stands, by its selected branch's children.
- **Silent (D4).** Only an element that selects nothing is said: it goes, with `mce.nothing_selected` (`removed: true`),
  which the text model raises with no address. `mceResolvedIn` doesn't count these, so CR-036 D10 doesn't skip such a part.
- **Nested:** each nested element in the selected branch is resolved first, every choice made before anything moves.
- **Repeats, docx4j CR-091 phase 3's rule:**
  - A property one element's content gives twice is put once, at the later's place. A `w:rFonts` takes the earlier's
    attributes it lacks. This holds in every `w:rPr`, a tracked original's list included (P6, reparts-w1's T2 and T4).
  - Outside a tracked original, a branch's `w:rFonts` takes the attributes it lacks from each `w:rFonts` before the
    element, those then gone. In a run's, a style's or a level's `w:rPr` the objects package's CR-022 merge gives the same.
    In a mark's (`ParaRPr`, where CR-022 keeps the later) this is docx4j's reading, inferred there.
  - A tracked original's own items, outside the element, are left as written, as docx4j leaves them.

**A nested element's `Requires` (section 2.2).** `src/opc/mce/preprocessor.mts`:
- `readInPlace` records each mc:Choice's required namespaces before a branch's content moves, beside the `mc:Ignorable`
  lists it recorded for CR-030.
- `choiceUnderstood` and `nothingSelected` read the record, so a nested element is decided where it was written.
- The two records are `WeakMap`s shared by every pass over one DOM. This pass moves content the package's hook then
  visits: a `w:rPrChange` in a branch whose own element requires a prefix the outer element declares.
- The resolving load gets the fix with it. A run-level element nested as check 86's N1 nests it, `x14` declared only on
  the outer element, took the inner Fallback before (blue) and takes Word's Choice now (green), by `preprocessAlternateContent`
  and by `mcePreprocess: true` alike. The default load's readers already read green.

**Found on the way: a fragment's prefixes.** The objects package's `wml()` declares its standard prefixes on the wrapper it
builds with `setAttribute`. xmldom's `lookupNamespaceURI` sees only declarations the parser or `setAttributeNS` made, so
on `insertOoxml`'s fragment route a fragment's `Requires="w14"` read as unbound, and the Fallback was taken.
- The reading of a `Requires` prefix now walks the declarations themselves (`namespaceInScope`), with `lookupNamespaceURI`
  as the last resort.
- CR-030's `mc:Ignorable` reading still uses `lookupNamespaceURI`. On that route its warning is discarded.
- Worth a line to the objects package: `setAttributeNS` with the XMLNS namespace there would put the wrapper's
  declarations in scope for any reader.

**Measured** (`test/mc-rpr.test.mjs`): 26 sources, each by both load routes, held to Word's save read the same way. The
sources are symex1 to symex4's 11, mcvanish1's 2, reparts-w1's 7 and check 86's 6. The facts are every run's own
properties by character, every mark's, every tracked original, and the styles, defaults and levels a source writes an
element or a repeat in: 367 facts a route. All agree but what is pinned:
- **Word's save normalising:**
  - q03's style originals, a `w:lang` added and one `w:sz` dropped (section 1's one fact of 228);
  - mcvanish1's V5 and check 86's R4, an off toggle nothing beneath turns on, left out by Word's save, the run reading
    the same;
  - reparts-w1's rp2 and rp3, a `w:cs` of Times New Roman written into the defaults' `w:rFonts` (docx4j's aside).
- **Plain repeats, no element: the objects package's reading, not this CR's.** reparts-w1's T1 and T3 are a tracked
  original's list keeping both copies of a plain `w:color` and `w:rFonts`. T6 is a mark's second plain `w:rFonts`
  replacing the first, which objects CR-022 left unmeasured. Word merges all three.
  - Every other plain case of reparts-w1 (S1, S3, D1, H1, H3, F1, F3, L1) reads as Word's save here, through objects
    CR-022. docx4j's CR-079 merges only in the main document part, so this package is ahead of docx4j there.
  - T1, T3 and T6 are left for the objects package and Jason. T6 reads as Word's save since objects 0.10.0 (its CR-026,
    `289a676`, from this CR's section 11), and the test's pin lost it with the raise (CR-041, 23 December 2026).

Beyond the facts:
- mcvanish1 through the text model is docx4j's `wordsMcvanishRound` string for string, by both routes, `small_caps: upper`
  too; `Paragraph.text` leaves the hidden runs out.
- Word's save of symex1's `s03` (seven emoji runs, each with Word's `w16se` pair) reads Segoe UI Emoji in each run, holds no
  `part.skipped`, and saves after an edit (refused before), its run-level `w16se:symEx` pairs written as read.
- An untouched save is byte for byte, the element kept. An edited save leaves no element in any `w:rPr`, loses nothing,
  and reads as before. `isUnchangedSinceRead` agrees.
- `insertOoxml` by both routes; nothing selected by both routes; the containers no round has (a math run's, a control's).

Run against `9348b15`'s source, 11 of the 14 tests fail. The three that pass hold there too: the manifests, the untouched
save and `isUnchangedSinceRead`. The `s03` text model still reads no
emoji: `w16se:symEx` as text is WD 0.104's REQ-601 (section 8).

**The suite and the corpus.** The whole suite: 2,194 of 2,194 on Node 24 (the 14 new among them), typecheck clean. Then
section 5's save comparison, `9348b15` against this change:
- **The corpus:** 1,919 packages, every one under `test/` and docx4j's `charts/`. Each was read with every part unmarshalled
  and saved twice, at the defaults and with both checks off, recording each saved part's hash, each refusal and each
  part's warnings: 3,838 saves, 45,667 saved parts, 19 refused and 140 failing to load alike.
- **1,901 are identical** in all of it.
- **The 18 that differ** are this phase's own round files that hold the element: 16 sources, and Word's saves of `p01` and
  `s03`, which keep their own. Each part holding one now reads with no `part.skipped`, and is written with the branch
  Word reads, plainly.

**Not done:** under `mcePreprocess: true`, an element in a `w:rPr` inside a block-level branch the hook later discards is
resolved first, so its `mce.nothing_selected`, if it selects nothing, is said of content no reader meets. That is a
corner of a corner, and the default load reads every branch.

**Tests:** `test/mc-rpr.test.mjs`, 14. The rounds are copied unedited into `test/mc-rpr/`, each with a SHA-1 manifest:
- `symex/`: the sources, Word's saves, texts and trimmed results; `s03`'s PDF is kept, the others are left on the share
  (`pdfsLeft`).
- `mcvanish1/`: everything, with both PDFs.
- `reparts-w1/`: under docx4j-76's leave, with every PDF.

## 11. Phase 2 record, 20 December 2026

Jason: "send the Objects package its follow-ups; do phase 2, then commit and push" (20 December 2026). Each message cites
the commit that carries phase 1, sent once it was pushed.

**The editor** (`../docx4j-ts-editor`) is told:
- An edited save of a document holding an emoji, or any `mc:AlternateContent` in a `w:rPr`, is no longer refused. The
  readers read the branch Word reads.
- It reaches the editor with this package's next release, which is Jason's call. With 0.9.0 the refusal stands.
- Meanwhile `mcePreprocess: true` resolves such an element already (section 1), at the price of resolving every element
  in the part the load reads.

**The objects package** (`../docx4j-generated-objects-ts`) is sent three follow-ups. None blocks this CR.
- **reparts-w1's T6:** a paragraph mark's `w:rPr` giving `w:rFonts` twice, plainly.
  - Word's save merges the two (Courier New with MS Mincho).
  - CR-022's `MERGED_IN` merges a run's `w:rFonts` but not a mark's (`ParaRPr`), which keeps the later and calls the
    case unmeasured. reparts-w1 measures it.
- **reparts-w1's T1 and T3:** a run's and a mark's tracked original (`CTRPrChange.RPr`, `CTParaRPrOriginal`, the
  `egrPrBase` list) giving `w:color` and `w:rFonts` twice, plainly.
  - Word's save writes one `w:color`, the later, and one merged `w:rFonts`.
  - The list keeps both. That is a list, not an overwrite, so `onOverwrittenElement` never sees it.
  - docx4j leaves the same to its CR-079, on Jason's call. This CR merges only what an element's branch gives (P6, T2,
    T4).
- **`wml()`'s wrapper:** `parseFragment` copies the neutral element's declarations onto the wrapper chain, or onto a
  global element, with `setAttribute`.
  - xmldom's `lookupNamespaceURI` sees only declarations the parser or `setAttributeNS` made. So in a fragment no prefix
    resolves (`w14`, even `w`), and a `Requires` or `mc:Ignorable` read in a fragment's hook finds nothing.
  - `setAttributeNS('http://www.w3.org/2000/xmlns/', name, value)` puts them in scope.
  - This package reads `Requires` from the declarations themselves now (`namespaceInScope`, section 10), so nothing here
    waits on it.

reparts-w1's paragraph properties given twice (S3, D1, H3, F3, L1, and T5's tracked original) read as Word's saves already,
through CR-022.

