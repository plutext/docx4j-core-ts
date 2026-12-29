# The parity goldens

One JSON file per `.docx` fixture, recording what **docx4j** answers for it: the effective
paragraph, run and table properties from `PropertyResolver`, the list label and counters from
`Emulator`, and the document font of every character from `RunFontSelector`. They are the
contract `@docx4j/core-ts` meets in CR-001 Phase B — steps 2, 3 and 4 made the TypeScript
resolver, emulator and selector produce the same answers, and `test/parity.test.mjs` compares.
**Every recorded answer is reproduced**: zero differences on all 60 (45 until 2026-09-28, 46 until CR-007), over the effective
properties, the style resolutions, the table styles, the labels and counters, and the font
spans.

Produced by [`../java/`](../java/README.md), which documents the shape of a golden field by
field, the font environment they are made in, and the four accessors it asks docx4j for.
Read that first; this file is the review guide.

## Provenance

| | |
|---|---|
| docx4j | branch `VERSION_17_3_0`, commit `a8d20c1cc0d168ec940ed9ed1b08a91c50ec492f` (2026-09-28), from the weekly parity workflow's refresh (pull request #1, merged 2026-09-29): every answer the same as at `7fba7a1507fc01fdd7f4dc2f79cdbd6988c044f7` (`VERSION_17_1_1`, 2026-09-19, which Phase B was ported against), and `invoice_Saxon_XPath2` added |
| docx4j-core jar | `docx4j-core-17.3.0-SNAPSHOT.jar`, SHA-256 `ed92b2e826456394…` (a jar is not reproducible: an identical rebuild gives a new hash, which is why the weekly diff ignores this line) |
| harness version | 3 (docx4j's own `McSelection` chooses the `mc:AlternateContent` branch; version 2 chose it, version 1 also used reflection for the parity accessors) |
| fixtures | the 9 `.docx` in `test/fixtures/` and the 37 in `test/fixtures/parity/` (see `test/README.md` for their provenance) |
| fonts | docx4j's symbol, croscore, crosextra and theme2023 jars alone; the machine's own fonts are not discovered |

## Regenerating them

```
cd ../docx4j
mvn -q -pl docx4j-core,docx4j-JAXB-ReferenceImpl,docx4j-export-fo-fonts-symbol,docx4j-export-fo-fonts-croscore,docx4j-export-fo-fonts-crosextra,docx4j-export-fo-fonts-theme2023 -am -DskipTests -Dgpg.skip install
cd ../docx4j-core-ts/test/java
mvn -q -o compile exec:java -Dfixtures=../fixtures -Dout=../golden -Ddocx4j.commit=$(git -C ../../../docx4j rev-parse HEAD)
```

About three seconds. Two runs differ only in the header's `date`; that was checked by running
twice into two directories and diffing, and again across two different builds of
`docx4j-core` — every answer identical, only `docx4jCoreJarSha256` moved. Checked again at
harness version 3 (2026-09-19).
`.github/workflows/parity.yml` does the same weekly against docx4j's head and opens a pull
request when an answer changes.

## What is here

| golden | stories | paragraphs | numbered | runs | font spans | styles | tables | fonts | KB |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| `HelloWordOnline` | 1 | 1 | 0 | 2 | 2 | 4 | 0 | 1 | 7 |
| `Mac_OSX_Fonts` | 1 | 8 | 0 | 62 | 62 | 4 | 0 | 5 | 56 |
| `NumberingImplicitNumId` | 7 | 19 | 6 | 30 | 24 | 81 | 0 | 4 | 119 |
| `NumberingIndents` | 9 | 30 | 8 | 49 | 27 | 12 | 0 | 2 | 101 |
| `article-section-NotIsLgl` | 1 | 8 | 6 | 6 | 6 | 23 | 0 | 8 | 49 |
| `article-section-isLgl` | 1 | 8 | 6 | 6 | 6 | 23 | 0 | 8 | 49 |
| `comments-two` | 2 | 4 | 0 | 9 | 5 | 11 | 0 | 1 | 18 |
| `fonts-author-had` | 1 | 3 | 0 | 6 | 6 | 22 | 0 | 3 | 26 |
| `fonts-cjk-linebox` | 1 | 36 | 0 | 36 | 40 | 22 | 0 | 9 | 109 |
| `fonts-cs-off` | 1 | 7 | 0 | 14 | 14 | 23 | 0 | 2 | 35 |
| `fonts-georgia` | 1 | 4 | 0 | 8 | 8 | 22 | 0 | 2 | 27 |
| `fonts-hebrew-no-cs` | 1 | 6 | 0 | 12 | 12 | 22 | 0 | 3 | 35 |
| `fonts-light-bold` | 1 | 4 | 0 | 8 | 8 | 22 | 0 | 3 | 27 |
| `fonts-missing-slots` | 1 | 5 | 0 | 10 | 39 | 22 | 0 | 3 | 35 |
| `fonts-modesOfApplication` | 1 | 9 | 4 | 10 | 10 | 10 | 0 | 8 | 36 |
| `fonts-segoe-ui` | 1 | 5 | 0 | 10 | 10 | 22 | 0 | 3 | 30 |
| `fonts-space-cjk` | 1 | 5 | 0 | 10 | 107 | 22 | 0 | 2 | 53 |
| `fonts-symbol-and-emoji` | 1 | 6 | 0 | 12 | 12 | 22 | 0 | 5 | 31 |
| `fonts-theme-lang` | 1 | 2 | 0 | 4 | 4 | 22 | 0 | 1 | 24 |
| `fonts-unresolvable` | 1 | 8 | 0 | 16 | 16 | 22 | 0 | 7 | 39 |
| `header-no-rels` | 6 | 13 | 0 | 11 | 6 | 10 | 0 | 1 | 26 |
| `hyperlink_dupe` | 1 | 3 | 0 | 10 | 5 | 14 | 0 | 3 | 21 |
| `invoice` | 2 | 14 | 0 | 15 | 11 | 13 | 1 | 1 | 33 |
| `invoice2013` | 1 | 27 | 0 | 41 | 40 | 26 | 2 | 2 | 72 |
| `loadAndSave` | 10 | 60 | 0 | 106 | 56 | 63 | 1 | 6 | 192 |
| `numbering-default-style-numbered` | 1 | 5 | 3 | 10 | 10 | 23 | 0 | 2 | 36 |
| `numbering-label-ilvl0` | 1 | 29 | 13 | 58 | 58 | 28 | 0 | 2 | 123 |
| `numbering-leader-kinds` | 1 | 7 | 5 | 14 | 14 | 22 | 0 | 2 | 47 |
| `numbering-level-pstyle-in-ppr` | 1 | 12 | 6 | 24 | 24 | 24 | 0 | 2 | 57 |
| `numbering-level-vs-style-indent` | 1 | 8 | 6 | 16 | 16 | 25 | 0 | 2 | 47 |
| `numbering-lvlrestart` | 1 | 18 | 16 | 36 | 36 | 22 | 0 | 2 | 89 |
| `numbering-numstylelink-separate` | 1 | 10 | 9 | 20 | 20 | 23 | 0 | 2 | 57 |
| `numbering-override-rpr` | 1 | 8 | 6 | 16 | 16 | 22 | 0 | 2 | 48 |
| `numbering-shared-abstract` | 1 | 7 | 6 | 14 | 14 | 22 | 0 | 2 | 44 |
| `numbering-stories-coretests` | 6 | 36 | 27 | 78 | 65 | 22 | 0 | 2 | 143 |
| `numbering-stories` | 6 | 36 | 27 | 78 | 65 | 22 | 0 | 2 | 143 |
| `numbering_indentation` | 1 | 12 | 4 | 59 | 59 | 5 | 0 | 2 | 68 |
| `numbering_indentation_firstline` | 1 | 13 | 5 | 71 | 71 | 7 | 0 | 3 | 93 |
| `startOverride` | 1 | 13 | 12 | 12 | 12 | 23 | 0 | 5 | 71 |
| `styles-default-pstyle` | 1 | 7 | 0 | 10 | 10 | 24 | 0 | 3 | 36 |
| `styles-linerule` | 1 | 3 | 0 | 3 | 3 | 23 | 0 | 1 | 26 |
| `styles-no-size-anywhere` | 1 | 4 | 0 | 4 | 4 | 22 | 0 | 1 | 26 |
| `styles-numpr-ilvl-only` | 1 | 6 | 5 | 7 | 7 | 24 | 0 | 2 | 37 |
| `styles-table-default` | 1 | 9 | 0 | 12 | 12 | 24 | 3 | 2 | 38 |
| `tracked-changes` | 4 | 80 | 5 | 68 | 60 | 18 | 1 | 7 | 140 |
| **total (45)** | **88** | **618** | **185** | **1113** | **1112** | **984** | **8** | | **2617** |

2.6 MB in all, the largest golden 192 KB (`loadAndSave`). Nothing is truncated: a golden
records every style in the styles part, every paragraph of every story, every run of every
paragraph and every font span of every run, because a parity failure is usually in the case
nobody thought to keep.

## Reading them the first time

The point of this review is to decide whether these are the right answers to hold the port
to. Things worth a look, and things found while producing them:

- **Nothing threw.** Every `notes` array is empty: no style resolution raised
  `CyclicStylesException`, no `Emulator` call failed, no font selection failed, on any of the
  45 fixtures. (The harness records an exception's message in place of the value and lists it
  in `header.notes`, so a cyclic-styles fixture would be a legitimate golden rather than a
  gap. There is no such fixture yet; CR-015's cyclic cases live in docx4j's own tests.)
- **The story rule.** `numbering-stories.json` is the one to read: the body numbers 1 2 3, the
  text box starts again at 1 2 3, and the body then continues 4 5 6 — the text box's
  paragraphs sit in the main story's list, in document order, but count in a story of their
  own. The header runs 1 2 3 and the footer 4 5 6 from the state they share, and the
  footnotes, endnotes and comments parts each count from 1. That is exactly docx4j's
  `NumberingStoriesTest`, which CR-014 probe P7 measured in Word.
- **`stateAfter`.** Every numbered paragraph carries the story's counters after it, keyed
  `<abstractNumId>/<ilvl>`, with `encounteredAlready` and `resetPending` — and the `w:num`
  start overrides spent so far. `startOverride.json` shows two overrides spent (`1/0`, `2/0`)
  and the deeper levels sitting at their start with a reset pending. This is what makes a
  counting difference in step 3 land on the paragraph that caused it.
- **Font spans are real.** `fonts-missing-slots` folds ten runs into thirty-nine spans:
  "café über façade" splits at each accented character, Liberation Sans for the ASCII and
  Times New Roman for the rest, which is the ascii/hAnsi slot dispatch of
  [MS-OI29500] 17.3.2.26. `fonts-space-cjk` gives 107 spans from 10 runs.
- **Tables.** Only 8 tables in the whole corpus, 3 of them in `styles-table-default`, which is
  CR-015 phase 4's probe: a table naming no style and one whose chain reaches the default
  table style both get Word's built-in Normal Table (`w:tblInd` 0, cell margins 108/0/108/0)
  and `reachesDefaultTableStyle: true`; a table whose chain does not reach it gets no cell
  margin at all and `false`. There is no docx4j API for that flag — the harness recomputes it
  from the style chain (see the harness README's table of what it asks docx4j for).
- **Deleted text is kept.** `tracked-changes.json` records the run inside `w:del` with
  `deleted: true` and its text (" A deletion"), rather than dropping it: `w:delText` is its
  own class in the object model, not a `w:t`, and a port that forgot it would silently lose
  half a tracked change.
- **The default font, and the theme.** 28 of the 45 fixtures have **no theme part** — the
  probe documents are minimal — and `fonts.themePart` / `fonts.defaultFont` record that
  explicitly, because a theme reference that cannot be answered changes every font span in
  the document. Sixteen of those 28 resolve `minorHAnsi` to **Aptos**, which is what Word 365
  does with a themeless document and what docx4j answers since CR-001 batch 49
  (`docx4j.fonts.defaultTheme`, left at its default here). These goldens come from the merged
  branch, so that is the branch's own answer and not a preview of it.
- **Mapping is meaningful, not a row of nulls.** With only docx4j's font jars available the
  `IdentityPlusMapper` still decides: Aptos → Akasia and Aptos Display → Intos Display by
  metric clone (the theme2023 jar), Calibri → Carlito, Arial → Arimo, a
  `w:altName` chain (`fonts-unresolvable`'s Probe D → Arial → Arimo), Word's own default for a
  face it cannot find (Probe B → Calibri → Carlito), a face of the same class
  (Liberation Serif → Tinos), and `UNMAPPED` where nothing stands in (Malgun Gothic). That
  covers every pass of CR-016 phase 3's precedence template, which is what step 4 ports.
- **`mc:AlternateContent`.** Resolved by docx4j's own `McSelection` (CR-021 phase 1) with
  `docx4j.jaxb.mc.preferChoice` set to the prefixes this package understands, so a text box
  appears once, from its `wps` Choice, rather than twice with its VML fallback. That is what
  Word draws, and what the TypeScript side resolves on the DOM before unmarshalling. docx4j's
  own default (the property empty) would give the fallback, and so would its mc-preprocessor.
  See the harness README, which lists the eighty-four prefixes.

## `xpath/`: what docx4j's `getJAXBNodesViaXPath` selects (CR-006)

One JSON file per `.docx` fixture, recording what docx4j's binder answers for each of the XPath
harness's 47 expressions over the main document part: every hit's path, the kind of node, and the
class of the object docx4j associates with it. The contract `XmlPart.selectObjects` meets, compared
by `test/xpath-parity.test.mjs`: the same hits in the same order, each object of docx4j's class and
an object of the part's own tree. **Zero differences.** The harness and the form of a golden are in
[`../java/README.md`](../java/README.md#the-xpath-harness-cr-006).

| | |
|---|---|
| docx4j | the 17.2.1 release from Maven Central (`docx4j-core-17.2.1.jar`, SHA-256 `676c17c978995592…`), tagged `docx4j-17.2.1` at `0e8e7633ef46012e0d3603339728b83ed21d5045`. The XPath and binder code has not moved in years, so a release is as good an oracle here as the head, and needed no build; the weekly workflow regenerates these from the head with the rest |
| harness version | 1 |
| fixtures | all 46 `.docx` (the 45 of the parity goldens and `invoice_Saxon_XPath2.docx`); 43 with hits, and three - `loadAndSave`, `numbering-stories`, `numbering-stories-coretests` - recorded without, since their main part marshals an `mc:AlternateContent` (a text box), which docx4j keeps with both branches and this package resolves before it unmarshals |
| hits | 6,016: 5,124 elements, each with a class; 778 text nodes and 114 attributes, with which docx4j's binder associates nothing and this package the owning element's object (CR-006 section 2) |

Regenerate with `-Dexec.mainClass=org.docx4j.parity.XPathHarness -Dout=../golden/xpath` on the
command above. Two runs differ only in the header's `date`, checked by running twice into two
directories and diffing (2026-09-27).

**2026-10-08: the 16 CR-007 table fixtures joined**, which CR-007 had added to the parity goldens
but not to this oracle (the weekly workflow of 2026-10-05 reported them as `(new)` in pull request
#2). They were made from the docx4j 17.3.1 release (`docx4j-core-17.3.1.jar`, SHA-256
`f07a500a7eb59ca4…`, tag `docx4j-17.3.1` at `5cf47d7522ca385e0b16c452394b9f8eb341fd68`, the commit
their headers record), and are the same answers, header fields aside, as the workflow's from
`VERSION_17_3_1`'s head `ff2e6e40f`. The 46 above were left as they were: the same release
reproduces every one of them too (checked the same day, all 108 goldens, header fields ignored).
Now 62 goldens: 58 with hits, and four without, `tables-textbox-in-cell` (a text box in a cell is
the point of that fixture) joining the three above; 11,320 hits in all, 9,785 elements, 1,381 text
nodes and 154 attributes.

## CR-007: the table context (harness version 4, 2026-10-04)

All 60 goldens were regenerated at harness version 4 from docx4j `VERSION_17_3_1` at
`843ac12df0c1279308c02ce479ff8bdf7b29d808` (CR-030 phase 5; local, not pushed when this was
written), jar `docx4j-core-17.3.1-SNAPSHOT.jar`, SHA-256 `b58d718ef31f152a…`. The provenance table
above describes the 46 as they were before; **every answer those 46 recorded is unchanged** (checked
by stripping the new keys and comparing all 46), and the new keys are additions:

- `styles.appliesTableStyleSizeJcException`;
- per table, `context` (the style it resolves to, the look, band sizes, row and column counts, each
  row's and cell's conditions);
- per paragraph in a table cell, `cell` (table style id, conditions, the in-context `effectivePPr`
  and `paragraphMarkRPr`), and `effectiveRPrInCell` on its runs.

Fourteen fixtures were added under `fixtures/parity/` (`test/README.md`): docx4j CR-030's twelve
Word probes `tables-*.docx`, and `tables-conditions.docx` with `tables-conditions-mode12.docx`, made
here for the condition arithmetic the probes do not reach (195 table paragraphs under 22 distinct
condition sets each). Zero differences on all 60. The counts table above covers the first 45 only.

**Regenerated again the same day at `0349796f9`** (docx4j CR-030 D11: a band size stated nowhere
means no banding; jar SHA-256 `0bd93ee753a6c426…`), with docx4j's probes T9 and T10
(`tables-banding-merged-row`, `tables-banding-band-size`) added: 62 goldens. Twenty of the 60 moved,
in `rowBandSize`, `colBandSize` and `conditions` only. CR-007 section 7.

## docx4j 17.3.2 (2026-10-12)

All 62 goldens and the 62 under `xpath/` were regenerated from the docx4j 17.3.2 release on Maven
Central (`docx4j-core-17.3.2.jar`, SHA-256 `b484633603f75151…`, tag `docx4j-17.3.2` at
`856afc5dace914815b6092fd549bc28e5ba7014d`, a descendant of `0349796f9`), harness version 4,
with a scratch Maven repository. Header fields aside, two answers moved, both a paragraph mark's
`paragraphMarkRPr` where the mark names a character style (`NumberingIndents`, a `PageNumber`
mark at 12pt where it was 8pt; `fonts-modesOfApplication`, a `SubtleReference` mark): docx4j
`fb2a764f7` resolves the mark's `w:rStyle` as a level, which this package now does too. Every
other answer, and every XPath hit, is unchanged. CR-001 section 22.

## docx4j 2e381ef26: CR-034's colour merge (2026-10-12)

All 62 goldens and the 62 under `xpath/` regenerated at docx4j `2e381ef26` (CR-034 phase 2,
`VERSION_17_3_3`, local and not pushed when this was written), built from a `git archive` export
with a scratch Maven repository: jar `docx4j-core-17.3.3-SNAPSHOT.jar`, SHA-256
`f805ae4be89897e3…`, harness version 4. Header fields aside, two answers moved, both from a colour
now inheriting as one: `fonts-modesOfApplication` (main paragraph 5, run 3: the `effectiveRPr`
colour loses `Heading1`'s `themeShade`) and `invoice2013` (table 0: the `effectiveTableStyle`
borders take the table's own `color="auto"` over `TableGrid`'s `themeColor`). No XPath hit moved.
CR-008 section 6.

## docx4j 17.3.3, and `revisions/` (2026-10-20)

All 62 goldens and the 62 under `xpath/` were regenerated from the docx4j 17.3.3 release on Maven
Central (`docx4j-core-17.3.3.jar`, SHA-256 `ec27210095a880f3…`, tag `docx4j-17.3.3` at
`c95b55be6832ff716131ffdbd7006755db92f696`, a descendant of `2e381ef26`), harness version 4, with a
scratch Maven repository. The harness's `MC_PREFER_CHOICE`, recorded in every header as
`mcPreferChoice`, now names the readers' 104 prefixes (`READ_UNDERSTOOD_PREFIXES`, CR-010 sections
11.5 and 15) where it named an older copy of load's 84. Header fields aside, no answer moved and no
XPath hit. CR-011 phase 0.

## `revisions/` at harness version 2: the comments each resolution leaves (2026-10-21)

The harness now records, after each resolution, the comments it leaves: `comments.parts`, the comment
parts the main document part still has; `comments.entries`, the ids of the comments part's entries;
and `comments.starts`, `ends` and `references`, the ids of the comment markers in the package's XML
parts under `word/`. The test reads the same from the package as saved. Regenerated from docx4j
`VERSION_17_3_4` at `a8bc6cda93ffdde75df270fc411826fc0080923f` (built from a `git archive` into a
scratch Maven repository, `docx4j-core-17.3.4-SNAPSHOT.jar`, SHA-256 `c7210a1c10a1707e…`), the commit
that completes docx4j CR-043 section 15, which CR-002 section 54 ports: a comment whose range a
resolution empties goes whole wherever its markers were, and the comment parts with the last. Six
fixtures were added with it (docx4j's `revisions/cr043/comments/`, `revisions/python/artefact8/` and the
editor's `review-for-word.docx`), 96 in all. Header fields and the new `comments` aside, no answer of
the 90 moved. This package's code before section 54 differs from the new goldens on six fixtures, all
in `comments`.

When this was written, docx4j's commits from `d18693760` on were not yet on GitHub, whose
`VERSION_17_3_4` stood at `5c691fc1f`, before the rule; the weekly workflow, which builds that head,
would record the old comments until they are pushed.

## docx4j 17.3.4, and `text/` (2026-10-23)

All 62 goldens, the 62 under `xpath/` and the 96 under `revisions/` were regenerated from the docx4j
17.3.4 release on Maven Central (`docx4j-core-17.3.4.jar`, SHA-256 `70d6f1f4782732d5…`, tag
`docx4j-17.3.4` at `8f455ebab6f24c401d7d06e5c112063f4555b335`, a descendant of `a8bc6cda9` and
`c95b55be6`), harness versions 4, 1 and 2, with a scratch Maven repository. Header fields aside, no
answer moved, no XPath hit, and nothing listed, resolved or left of the comments. `text/` was added,
from the same release (below). CR-012 section 20.

## docx4j `VERSION_17_3_5` at `5163c2986` (2026-10-24)

All 62 goldens, the 62 under `xpath/`, the 96 under `revisions/` and the 282 under `text/` were
regenerated from docx4j `VERSION_17_3_5` at `5163c29862ed6c6b5f6a707fc30c98e009e3c05d` (pushed; built
from a `git archive` into a scratch Maven repository, `docx4j-core-17.3.5-SNAPSHOT.jar`, SHA-256
`3ccd10ffa0c17ebe…`), harness versions 4, 1, 2 and 1. It holds docx4j's CR-059 (its `wml.xsd`'s boolean
attribute defaults) with `82c64bf14`, which reads `w:framePr/@w:anchorLock` as stated: a `w:framePr`
is empty only with `w:anchorLock` absent too, and a merge keeps the style's where the more specific one
omits it, where docx4j had written `isAnchorLock()`'s `true` out. Eight answers moved, each a
paragraph's `effectivePPr` losing `w:anchorLock="true"`: five in `loadAndSave.json`, two in
`NumberingImplicitNumId.json`, one in `NumberingIndents.json`. The catalogue's `isEmptyFramePr` and
`mergeFramePr` follow (CR-015 section 11). It holds docx4j's CR-060 and CR-061 too (run properties read
as Word reads them, colours written plainly on save), which moved no answer: no fixture holds a value
whose reading they change. Header fields aside, nothing else moved, no XPath hit, nothing listed or
resolved, and no text block.

## docx4j 17.3.6 (2026-11-10)

All 62 goldens, the 62 under `xpath/`, the 96 under `revisions/` and the 338 under `text/` were
regenerated from the docx4j 17.3.6 release on Maven Central (`docx4j-core-17.3.6.jar`, SHA-256
`712f549dcbf57df8…`, tag `docx4j-17.3.6` at `4afcf4be84a029a4eacb432e2ae3bb7a45d8bf7a`, a descendant of
`5163c2986` and of the 17.3.5 release, `64fae4cd0`, which `text/` recorded until now), harness versions
4, 1, 2 and 2, with a scratch Maven repository. Header fields aside, no property answer moved, no XPath
hit, and nothing listed, resolved or left of the comments. Every text golden's metadata gains
`repaired` (REQ-207, docx4j CR-075, this package's CR-031), `none` in each, since every fixture loads at
the default. One text answer moved: `suite/phase0/extraction-probe-inspect`'s `body/41`, an
`mc:AlternateContent` whose Choice requires `wpi` over a Fallback's picture of the ink, now reads the
Choice, as Word does and as this package has since CR-029, so its `PENDING` entry went. The weekly
workflow had found the same 338 on 2026-11-09 and failed to open its pull request (CR-001 section 27).

## docx4j 17.3.9, the property goldens alone (2026-12-29)

The 62 goldens in this directory, and not `xpath/`, `revisions/` or `text/`, were regenerated from the docx4j 17.3.9
release on Maven Central (`docx4j-core-17.3.9.jar`, SHA-256 `5740fdf00e33eeb9…`, tag `docx4j-17.3.9` at
`788512ca3b9a88f119e0f79998524231336f6503`), harness version 4, with a scratch Maven repository, for CR-039, the port of
docx4j CR-085. 55 of them moved, in three ways:
- **a character, table or numbering style's `effectivePPr`** (157 places): the harness asks for each style by its id, and
  a `w:pStyle` naming such a style is now read as the default paragraph style, as Word reads it;
- **the fonts in use and their mappings** (six goldens): the East Asian faces the theme gives where the document names no
  East Asian language, Japanese by default, and DengXian by its English name;
- **a table naming a missing style** (`tables-conditions` and its mode 12 copy): it takes the default table style, docx4j
  `2c7c2707f`, which this package doesn't port yet. `parity.test.mjs` pins it (`KNOWN_DIFFERENCES`).

CR-039 section 6.1 has the rest.

## `text/`: the text model (CR-012 phase 6)

One JSON file per WordprocessingML document under `test/fixtures/` and `test/text-extraction/`, at
any depth: 338 of them (282 when phase 6 recorded them, and the counts of readings, blocks and runs below
are phase 6's), at the directory's name and then the document's path
(`fixtures/parity/numbering-stories.json`, `text-extraction/suite/phase0/extraction-probe.json`).
Each records what docx4j's `org.docx4j.model.text` answers (its CR-046): the result's `metadata`, and
four `readings`, `accepted`, `original`, `markup` (with `markup_detail: author_date`) and
`everything` (every story included, every item that is off by default on), each its `options`, its
`plainText` (`PlainText.of`), its `blocks`, `comments` and `warnings`. A reading the same as an
earlier one is `sameAs` it: 178 `original` readings, 161 `markup` and 50 `everything`. The rest hold
31,075 blocks and 35,229 runs. Written by [`../java/`](../java/README.md#the-text-harness-cr-012)'s
`TextHarness`, and compared by `test/text-parity.test.mjs`, which reads the same documents through
`Texts.of` and `PlainText.of` with the same options and writes its side by the harness's rule.

What the test sets aside, on both sides:
- **Run boundaries** (CR-012 section 15.5): a block's runs are compared joined by docx4j's rule
  (`Extractor.addText`), since this package keeps runs apart where `Paragraph.text` holds text the
  model leaves out between them. The text is the same; only the boundaries differ.
- **Phase 5**, in 20 documents the test's `PENDING` names: an equation's text (5b, LaTeX in docx4j,
  its `m:t` text here), the chart and SmartArt blocks (5c) and an `altChunk`'s content (5e) that
  docx4j reads and this package doesn't yet, and a nested field's stored result (5a), which docx4j's
  block model reads as the nested field's result and this package as part of the outer instruction.
  Each flag must still set aside something that differs, so a phase arriving fails the test until its
  entries are removed.

Everything else is compared exactly: every other block, run, field, numbering, table row and cell,
comment and warning, the plain text of every reading in which nothing set aside differs, and the
metadata.

| | |
|---|---|
| docx4j | the 17.3.6 release, `4afcf4be8` (the 17.3.5 release, `64fae4cd0`, before it, from harness version 2; `VERSION_17_3_5` at `5163c2986` and the 17.3.4 release, `8f455ebab`, at version 1) |
| harness version | 2 |
| fixtures | the 254 `.docx`, `.docm` and `.dotx` committed under `test/fixtures/` and the 84 under `test/text-extraction/` (252 and 30 at phase 6) |

## `revisions/`: every story's tracked changes, and what each resolve-all leaves (CR-011)

One JSON file per `.docx` fixture whose `word/` parts hold revision markup, 96 of them, at the
fixture's own path under `test/fixtures/` (`revisions/check20/12-partner-missing.json`). Each records
what docx4j's `org.docx4j.model.revisions` answers (its CR-043): `listing`, what
`TrackedChanges.in` lists, each change's type, kind, author, date, id, text, part and the kinds of its
pieces; and `resolved`, for each of `acceptAll` and `rejectAll` with no filter, `rejectAll` by the
second author listed (where there are two or more), `acceptAll` of the `DELETED` type and `acceptAll`
of the `RUN_DELETION` kind (which splits a deleted paragraph, docx4j's U19), the count returned,
what is listed after, and (since harness version 2) the comments left. Written by [`../java/`](../java/README.md#the-revisions-harness-cr-011)'s
`RevisionsHarness` in the UTC time zone, which the header records, and compared by
`test/revisions-parity.test.mjs`, which runs in it too: a `w:date` without `w16du:dateUtc` is local
wall-clock time on both sides.

| | |
|---|---|
| docx4j | the 17.3.6 release, `4afcf4be8` (`VERSION_17_3_5` at `5163c2986` before it, the 17.3.4 release, `8f455ebab`, before that; `VERSION_17_3_4` at `a8bc6cda9` when harness version 2 was first recorded, the 17.3.3 release at harness version 1) |
| harness version | 2 |
| fixtures | the 96 `.docx` under `test/fixtures/`, at any depth, matching `REVISION_MARKUP` (`WordprocessingMLPackage.mts`) in a part under `word/`: 1,784 changes listed |
