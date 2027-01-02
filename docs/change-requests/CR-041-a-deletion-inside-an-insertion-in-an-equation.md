# CR-041: a deletion inside an insertion in an equation, kept, listed, resolved and read as docx4j does

**Status:** Implemented 2026-12-23, released in 0.10.0 (2027-01-02) (Jason, in the objects session: "push then do the port"; here, to "Should I
start that here?": "Yes, port + raise", 23 December 2026). A port of docx4j `28b5a4e91` and `c8c09a13d` (both on
`VERSION_17_3_10`, in no release yet), with no decision of its own: section 6 lists what it leaves.
- It needs the objects package's 0.10.0 (its CR-025, `modules/` regenerated from docx4j `c8c09a13d`), which types both forms.
  0.9.1 skipped the `w:del` and its text at the load (`part.skipped`, lost, so an edited save was refused). Built and tested
  against that package's pushed `2deff20`, linked with `npm install --no-save`, then on its 0.10.0 from npm (released
  2026-12-23, `2deff20` and the version); it goes with the raise, which is CR-035 phase B's first item (CR-035 section 3.1).

**Counterparts:**
- docx4j `28b5a4e91` (20 December 2026): a math run's nested form, round mathrev-w1, `MathNestedRevisionTest`.
- docx4j `c8c09a13d` (22 December 2026): a structure's nested form, round mathrev-w2, `MathStructureNestedRevisionTest`.
- The objects package's CR-025 (`da09f52`, `2deff20`): `CTMathRunTrackChange`'s content takes a `w:ins` or `w:del` of its own
  type, and `CTRPrChange` gains `del`.
- docx4j-python's CR-050, the same port there.

## 0. Summary

Word writes a deletion inside an insertion when one author deletes math another inserted:
- in a math run, `<m:r><w:ins><w:del>...</w:del></w:ins></m:r>` (round mathrev-w1). Word's save writes that form for an outer
  `w:ins` around an equation holding a deleted run, and draws the run struck through, as deleted;
- in a structure, a `w:del` inside the `w:ins` of its `m:ctrlPr`, in place of the `w:ins`'s `w:rPr` (round mathrev-w2;
  ECMA-376's `CT_MathCtrlIns`). Word reads that form silently, draws the structure deleted in the deleter's colour, keeps it on
  save, and writes it for an outer `w:ins` around a deleted structure.

Neither view has what such a deletion holds: not the accepted one (it was deleted) nor the original (it was inserted).
Accept All and Reject All both take it away.

## 1. Before

On objects 0.9.1 the load skipped the nested `w:del` and everything in it (`part.skipped`, class lost): an untouched save
copied the part, an edited one was refused by CR-025's gate. The listing had only the insertion, its text empty, and every
reader read the run as inserted: S2's fraction read `q=ab` in the accepted view (measured 2026-12-20 on `dfce2cb`, and again on
`2deff20` before this port, where the forms load but nothing here reads them).

## 2. docx4j's rules

From the two commits' `Lister`, `Resolver`, `Texts`, `Trees`, `TrackedChange` and `Extractor`:
- **The listing.** A nested wrapper in a math run is its own change, after the one around it and kept apart from it (a
  `BREAK` either side), as a run's is; it records the list it was listed in. A structure's nested `w:del` is its own
  structure change, `MathStructT.nestedIn` the `w:ins` it is in, kept apart from the insertion the same way.
- **A change's text.** A math run change's text is its content read as a run's: an insertion's as accepted, a deletion's as
  rejected, a wrapper nested in it by its own kind. So the insertion's text is empty and the deletion's is `y`.
- **A math run's resolution.** The wrapper is found again in the list it is in now: its `m:r`'s content, a wrapper's around
  it, or the `m:r`'s again once that wrapper was kept. Kept, its content takes its place there; not kept, it goes. Either
  way an `m:r` left with no text, looking into its wrappers, goes with its equation if that is left empty. So accepting the
  deletion alone removes the run; rejecting it brings `y` back as the insertion; accepting the insertion alone leaves the
  deletion in the run; rejecting the insertion removes the run.
- **A structure's resolution.** The nested deletion accepted: the structure goes. Rejected: the insertion stays, its run
  properties the deletion's. The insertion accepted: the deletion stays, now the structure's own (`m:ctrlPr/w:del`). The
  insertion rejected: the structure goes.
- **The plans.** Nothing changes: with both changes listed, each view removes the content.
- **The text model.** The fallback for an equation outside the LaTeX converter applies the view's rule to what is nested
  (`mathRunItems`). Markup finds a structure's own `w:ins` and `w:del`, a nested one included, among an equation's revisions
  (`mathRevisionType`), and writes the Reject All form deleted and the Accept All form inserted.
- **`OmmlToMathML`** draws such a structure as the deletion, by its author, and hides it in both views.

## 3. The port

- **`TrackedChange.mts`:**
  - the `mathRun` target gains `holder`, the list its `item` was listed in;
  - the `mathStructure` target gains `nestedIn`;
  - `mathTokens` lists a nested wrapper after the one around it, apart (docx4j's `mathRunChange`), and a structure's nested
    `w:del` after its insertion, apart;
  - `mathRunText` is a math run change's text (docx4j's `appendMathRunText`), `mathRunHasText` its `mathRunHasText`;
  - `mathOwner` is the list a wrapper is in now, by its `PARENT` (docx4j's `listOf` for an `m:r` and a wrapper);
  - `resolveMathRun` and `resolveMathStructure` resolve as section 2 has it;
  - `isCurrent`: a nested structure deletion is current while it is in the `w:ins` it was listed in, and a math run change
    while its `m:r` is in its list, so a view of a deletion whose insertion was rejected since does nothing (CR-002
    section 53's rule; docx4j's views throw instead).
- **`model/text/Extractor.mts`:** `mathRunsText` applies the view's rule to nested wrappers; `mathRevisionType` takes a
  structure's own `w:ins` and `w:del` and the `w:del` in that `w:ins`, by their `PARENT`s.
- **`model/content/mathText.mts`** (Office JS's equation text, `Paragraph.text`): a nested wrapper read by its own kind, and
  a structure whose `m:ctrlPr` `w:ins` holds a `w:del` hidden in both views. docx4j has no counterpart; Word draws both
  forms as deleted, and its saves of them read here as their inputs do (section 4).
- **`ResolvedView.mts`** needed nothing, as docx4j's plan didn't.

## 4. Tests

`test/math-revisions.test.mjs`, over `test/math-revisions/`:
- `mathrev-w1/` and `mathrev-w2/`: docx4j-76's rounds, each input, Word's save and Word's PDF, copied unedited from its
  archive with its leave, each input matching its round's SHA-256 pin; `docx4j/`: docx4j 17.3.10-SNAPSHOT's (`8697542b6`,
  which holds both commits) listing, Accept All and Reject All of every input and save, made by `MathRevProbes.java`. Each
  directory has a SHA-1 manifest.
- docx4j's `MathNestedRevisionTest` and `MathStructureNestedRevisionTest` mirrored, but for their LaTeX and MathML halves,
  which wait on CR-012 phase 5b's converters: the load and the save keep both forms with nothing skipped; Accept All and Reject
  All take them away; the deletion is listed apart; each change resolves alone; neither view has the content, in the text
  model and in Office JS's text; and a stale view does nothing.
- Every input and Word's save, by both load routes: nothing skipped, an untouched save byte for byte.
- Each file's listing is docx4j's, but for section 6's first item.
- Accept All and Reject All of each file leave what docx4j's leave, read here the same way.
- Each input reads as Word's save of it (`Paragraph.text`, the accepted and original views, Accept All and Reject All) in
  the jobs Word saved in the nested forms; markup too for the forms and nested jobs; moves left out (section 6).

## 5. Verification (2026-12-23)

Against docx4j 17.3.10 on the ten files: every Accept All and Reject All alike; every listing alike but section 6's first
item. Against Word's saves: every reading alike in forms, wrappers, nested and outer, by both load routes. The new test 16 of
16; the ten test files nearest (tracking, revisions and text parity, readers, fields and equations, text model, OMML, integer
attributes, run properties, kept branches) 665 of 665; the typecheck clean, on the objects package at `2deff20`. With the
raise's two test changes (CR-035 section 6.1), the full suite 2,411 of 2,411; on npm's 0.10.0, the typecheck clean and the
full suite 2,412 of 2,412 (one test more since, CR-036's).

## 6. Not in this CR

- **A run change's text around math.** docx4j's `Trees.appendText` reads a math run's `m:t` inside a run-level `w:ins`,
  `w:del` or move (since its CR-043 phase 1, `062bd4a44`); this package's run change reads `textOf`, which takes no math. So a
  `w:ins` around an equation is `text e=mc` there and `text ` here. Older than this port, in no revisions golden; the test
  pins it (`RUN_TEXT_WITHOUT_MATH`).
- **docx4j `5762e6b30`**, between the two commits: an equation with a `w:ins`, `w:del`, `w:moveFrom` or `w:moveTo` around its
  elements, read in markup by that revision. Here the input of such a job reads in markup as if the outer revision weren't
  there (wrappers O3 to O6, outer S3, S4, S6); Word's saves, which write the nested forms, read as docx4j's. Not ordered.
- **Moves around math.** Word's save of the moves job rewrote them: M1's move takes ` end`, and M3's and M4's math runs are no
  longer moved. docx4j and this package read the input alike; Word reads it otherwise. Recorded, not measured further.
- **Writing the nested form.** A tracked deletion here of an equation holding another author's insertion still puts the
  equation whole in one `w:del` (CR-002 section 62.2's D2, `equationRevisionIn`). Word's tracked `delete()` over such an
  equation is unmeasured; the rounds measured Word's save of a form given to it, not its own deletion.
- **The LaTeX and MathML converters** (CR-012 phase 5b), and with them docx4j's `OmmlToMathML` half of `c8c09a13d`.

## 7. Sources

- docx4j `28b5a4e91`, `c8c09a13d` and `5762e6b30`; its `MathNestedRevisionTest` and `MathStructureNestedRevisionTest`.
- docx4j-76's archive `~/claude-scratch-archive/docx4j/mathrev-w1-results/`, `mathrev-w2-results/` and their builders
  `mathrev-w1-src/build.py`, `mathrev-w2-src/build.py`.
- The objects package's `test/fixtures/cr025-probe/SOURCE.md`, which holds the same rounds' main parts.
