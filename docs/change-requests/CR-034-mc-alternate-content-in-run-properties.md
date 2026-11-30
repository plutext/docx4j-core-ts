# CR-034: `mc:AlternateContent` in run properties, resolved at load as Word reads it

**Status:** Proposed 2026-11-28, docs only. D1 decided by Jason the same day, through the portfolio session: "§7.18 option
(a), like docx4j" (the text extraction paper's section 7.18, uncommitted). D2 to D6 are open, each with a recommendation.
Nothing is built.

**Counterparts:**
- docx4j's CR-091, the reference: accepted 2026-11-28, its phase 1 built and uncommitted in docx4j's working tree.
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
- **D3. Where in the read.**
  - (a) First of the DOM passes in `XmlPart.preprocessed`, on every read (section 3.2).
  - (b) Inside the package's MCE hook.
  - **Recommended:** (a). It is a reading of the file, as CR-021's is, so it shouldn't depend on which hook a package set.
    Under (b) the re-read and the fragment route would have to remember it.
- **D4. Said, or silent.**
  - (a) Silent, as docx4j and as Word.
  - (b) A part warning naming each element resolved.
  - **Recommended:** (a). Every reader reads what Word reads, and Word's save does the same. A save of a part that holds one
    is no different from Word's save of it.
- **D5. The objects package.** docx4j admits the element in `EG_RPrBase`, and its phase 2 offers the schema change to
  docx4j-generated-objects-ts.
  - (a) No change there for this CR: after a read no tree holds the element, so the model needn't admit it.
  - (b) The objects package mirrors docx4j's schema, and this package adds docx4j's D4, a `resolve` for an element built in
    memory, since a built one would be written by a marshal and read by nothing.
  - **Recommended:** (a) now. (b) if the objects package mirrors `wml.xsd` for its own reasons.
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
  - **Recommended:** (a), and the WD or a Word round can move them later.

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
- **D6's two cases.**

Then the whole suite, and the 1,716-file save comparison of objects CR-024's verification. Every save but mcvanish1's is
expected byte for byte, since no other corpus file holds the shape.

## 6. Phases

- **Phase 0, the measurements:** done. Word's rounds (section 2), and this package's readings of them (sections 1 and 7).
- **Phase 1, the pass and its tests:** on Jason's word.
- **Phase 2, the hand-off:** the editor, whose documents hold emoji, is told that an edited save of such a document is no
  longer refused.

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
- Reading `w16se:symEx` as text: WD 0.104's REQ-601, not yet built here.
- The load pass's `mce.branches_differ` comparing an empty branch: CR-010's rule, put to Jason separately with WD 0.104.

## 9. Sources

- docx4j's `docs/developer/change-requests/CR-091-mc-alternate-content-in-run-properties.md`: uncommitted, read on 2026-11-28.
- The bridge share's `bridge/portfolio/` rounds named in section 2.
- CR-010 (keep at load), CR-022 in the objects package (a repeated child), CR-025 (the save gate), CR-029 (nothing selected).
