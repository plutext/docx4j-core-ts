# The Java parity harness

`@docx4j/core-ts` claims to be docx4j for TypeScript. This is how the claim is checked: a
small Maven project that loads every `.docx` fixture with **docx4j itself** and writes down
what docx4j answers — the effective paragraph, run and table properties, the list label and
counters, the document font of every character — as one JSON golden per fixture under
[`../golden/`](../golden/). The TypeScript port is then measured against those goldens
(`test/parity.test.mjs`), so the contract is docx4j's behaviour rather than anyone's reading
of it.

CR-001 section 14.3 specifies the harness and the shape of a golden; sections 6 and 14.2 say
what the port will compute. docx4j's own CR-014 (list numbering), CR-015 (property
resolution) and CR-016 (font selection and mapping) are what that behaviour was settled
against, Word-verified.

It is not part of the npm package and `npm test` does not run it. It is run by hand when the
fixtures or docx4j change, and weekly by
[`.github/workflows/parity.yml`](../../.github/workflows/parity.yml).

## Build docx4j

The harness resolves `org.docx4j:docx4j-core:17.3.6` (`pom.xml`'s `docx4j.version`, the latest
release when it was set, on Maven Central since 2026-11-08, which every committed golden is cut from but the 62 property goldens,
cut from 17.3.9 since 2026-12-29 with `-Ddocx4j.version=17.3.9`, CR-039 section 6.1, and the 338 text goldens, cut from docx4j
`0a0b8e703`, CR-012 section 33.5, but for one from `b07c6ff2e` (section 35.2), five from `4f78b9c15` (section 27.8) and three from `c107a79c3` (CR-001 section 30); **harness
version 4 needs docx4j CR-030's table context, which 17.3.1 is the first release to have,
`RevisionsHarness` docx4j CR-043's `org.docx4j.model.revisions`, first released in 17.3.3, and
`TextHarness` docx4j CR-046's `org.docx4j.model.text`, first released in 17.3.4, and since its version 2
CR-069's run members, first released in 17.3.5**, so the project does not compile against anything
earlier) and the JAXB implementation and four font jars
from your local Maven repository, so build them first from the docx4j checkout you want to measure.
**docx4j's answers move on its development branch, `VERSION_17_3_10`** (`<revision>`
`17.3.10-SNAPSHOT`, since 17.3.9 was released on 2026-12-17 from `VERSION_17_3_9`, commit
`788512ca3`, tag `docx4j-17.3.9`; the release branches are frozen at their releases:
`VERSION_17_3_9` at 17.3.9, `VERSION_17_3_8` at 17.3.8 (`568acb417`, 2026-12-06), `VERSION_17_3_7` at 17.3.7
(`6bd641973`, 2026-11-28), `VERSION_17_3_6` at 17.3.6 (`4afcf4be8`, 2026-11-08), `VERSION_17_3_5` at 17.3.5, `VERSION_17_3_4` at 17.3.4, `VERSION_17_3_3` at 17.3.3, `VERSION_17_3_2` at 17.3.2,
`VERSION_17_3_1` at 17.3.1, `VERSION_17_3_0` at 17.3.0, `VERSION_17_2_1` at 17.2.1, and before them
development was on `VERSION_17_2_0`, itself the renamed `VERSION_17_1_1`).
So to measure the head: build the sibling `../docx4j` on `VERSION_17_3_10` and pass
`-Ddocx4j.version=17.3.10-SNAPSHOT`, which is what the workflow does after reading `<revision>` from
its pom. A released version number is a trap a SNAPSHOT was not: if nothing was installed locally,
Maven takes Central's release and the harness measures that, not the head; the workflow builds
first, and so must you:

```
cd ../docx4j          # ../../../docx4j from here
git rev-parse HEAD    # the hash you will pass to the harness
mvn -q -pl docx4j-xjc-copy,docx4j-core,docx4j-JAXB-ReferenceImpl,docx4j-export-fo-fonts-symbol,docx4j-export-fo-fonts-croscore,docx4j-export-fo-fonts-crosextra,docx4j-export-fo-fonts-theme2023 -am -DskipTests -Dgpg.skip install
```

`docx4j-core` is the engine, `docx4j-JAXB-ReferenceImpl` the JAXB implementation it needs at
run time, and the four font jars are the harness's font environment (below). `docx4j-xjc-copy`
is a plugin dependency of `docx4j-generated-objects`' schema compilation, which `-am` does not
reach (it follows project dependencies only); a fresh local repository fails without it, a
well-used one hides the omission.

**One local repository, more than one docx4j.** `17.2.0` in `~/.m2` is whatever was
installed there last, which is not necessarily the commit you are about to name. Every
golden's header therefore carries `docx4jCoreJarSha256`, the first sixteen hex digits of the
SHA-256 of the `docx4j-core` jar that actually ran, beside the `docx4jCommit` the harness was
told about. If the two disagree with what you expect, rebuild before believing a golden.

**Use a separate local repository whenever the docx4j checkout is shared.** If anyone else may
be building docx4j at the same time — another session in `../docx4j`, another worktree, a
colleague on the same machine — an `install` into `~/.m2` overwrites their `17.2.0`
and theirs overwrites yours, and a golden can end up made from a jar neither of you meant. Give
the build and the harness run a repository of their own, and do not touch `~/.m2` at all:

```
mvn -Dmaven.repo.local=/tmp/parity-m2 -q -pl docx4j-core,... -am -DskipTests -Dgpg.skip install
mvn -Dmaven.repo.local=/tmp/parity-m2 -q compile exec:java -Dfixtures=../fixtures -Dout=... -Ddocx4j.commit=...
```

The same directory for both, and not `-o` on the first run there: it has to fetch the rest of
the dependencies from the network once. Measuring a commit the checkout has moved past is the
same rule the other way round — export it read-only (`git archive <hash> | tar -x -C <dir>`)
and build from that, rather than checking it out in a repository someone else is using. The
scheduled workflow always has a repository of its own, so this does not arise there.

## Run it

Java 21 and Maven 3.9.

```
cd test/java
mvn -q -o compile exec:java \
  -Dfixtures=../fixtures \
  -Dout=../golden \
  -Ddocx4j.commit=$(git -C ../../../docx4j rev-parse HEAD)
```

- `-Dfixtures` the fixtures directory: every `.docx` directly in it and every `.docx` under
  its `parity/` subdirectory (`.pptx`, `.xlsx` and loose `.xml` are skipped).
- `-Dout` where the goldens go; `../golden` to refresh the committed ones, a temporary
  directory to compare without overwriting.
- `-Ddocx4j.commit` recorded in every header. The harness never runs git itself.

About three seconds for 45 fixtures. It prints a line per fixture and exits non-zero if any
fixture failed.

## Reading a golden

One file per fixture, pretty printed, keys in a fixed order (insertion order, not
alphabetical, so a paragraph reads top to bottom). Five sections:

| section | what it holds |
|---|---|
| `header` | harness version, docx4j commit, docx4j version and jar hash, the date (the only value that changes between two runs), the fixture's name and byte size, the font environment, the `mc:Choice` prefixes (`mcPreferChoice`), and `notes` — anything the harness had to catch while producing this golden |
| `styles` | `defaultParagraphStyleId`, the document defaults (`pPr`, `rPr`), the `w:docDefaults` element as the part states it, and `byId`: for every style id, its type, `basedOn`, whether it is a default, and `effectivePPr(styleId)` / `effectiveRPr(styleId)` |
| `stories` | one entry per story — `main`, `header:<relId>`, `footer:<relId>`, `footnotes`, `endnotes`, `comments` — each with its part name and every `w:p` in document order |
| `tables` | every `w:tbl` of the main story: `tblStyle`, `effectiveTableStyle`, `reachesDefaultTableStyle`, and since version 4 `context`: what `PropertyResolver.tableContext(tbl)` reads (`tableStyleId`, `namesStyle`, `look`, `rowBandSize`, `colBandSize`, `rowCount`, `colCount`) and per row its `conditions` (`rowConditions`) and per cell `conditions` and `formatsText` (`forCell`) |
| `fonts` | the theme part and the default font it yields, `fontsInUse()`, `stylesInUse()`, and the `IdentityPlusMapper` decision per document font |

A paragraph carries `index` (0-based within the story), `paraId` (`w14:paraId` or null),
`pStyle` (the direct one or null), `text` (its first 80 characters, as a human check on the
address), `effectivePPr`, `paragraphMarkRPr`, `numbering` and `runs`. A run carries `text`,
`rStyle`, `deleted` (only when it is inside a `w:del`), `effectiveRPr` and `fontSpans`. Since
version 4 (core-ts CR-007, docx4j CR-030) a paragraph for which `cellContextOf(p)` is not null
also carries `cell`: `tableStyleId`, `conditions` (`TableStyleConditions.key`, in precedence
order), `textConditions` (the `w:tblStylePr` types which format text, in the order applied),
`formatsText`, and the in-context `effectivePPr` and `paragraphMarkRPr`; each of its runs carries
`effectiveRPrInCell`. The entries without a context are unchanged, and `styles` gains
`appliesTableStyleSizeJcException`. A
`numbering` is null where docx4j does not number the paragraph, and otherwise carries
`numString`, `isBullet`, `numFont`, `ind`, `ilvl`, `numId`, `labelRPr`, `lvl`, `indResolved`
(`NumberingDefinitionsPart.getInd`, which follows a level's linked style), `numRef` (docx4j's
resolution: `numId`, `ilvl`, `direct`, `notNumbered`, `reason`) and `stateAfter` (the story's
counters once this paragraph has taken its number).

Every property value is **XML**, marshalled by docx4j with its own namespace prefixes and no
declaration. The TypeScript side unmarshals it through the objects facade and compares object
trees, so neither formatting nor prefixes are part of the contract — only content. The
namespace declarations no element or attribute uses are stripped before the string is
recorded: docx4j's prefix mapper pre-declares all ninety-odd Office namespaces on whatever it
marshals, which was 3 kB of `xmlns:` on each of tens of thousands of fragments and ten times
the size of the goldens.

## What makes a golden the same everywhere

A golden is committed and diffed weekly, so two runs on two machines must agree.

- **Fonts.** `PhysicalFonts` discovery scans the machine, and the `IdentityPlusMapper`'s
  answer depends on what it finds. The harness turns system discovery off
  (`docx4j.fonts.discoverPhysicalFonts.enabled=false`) before anything constructs a `Mapper`,
  leaves jar discovery on, and puts exactly the symbol, croscore, crosextra and theme2023
  font jars on the classpath: CR-016 phase 0c's `-Dfidelity.fonts=jars` environment, the one
  it measured a headless container in, with the theme2023 jar (Akasia, Intos Display) that
  CR-001 batch 49 added for Word 365's Aptos and Aptos Display. The font cache goes to a
  fresh temporary directory each run so that a cache left by something else cannot reach a
  golden.
- **Markup compatibility.** Since harness version 3 the branch is docx4j's own choice, not the
  harness's: `TraversalUtil` in its default `McMode.READ` gives up the one branch
  `org.docx4j.jaxb.McSelection` selects (docx4j CR-021 phase 1) — the first `mc:Choice` whose
  `Requires` prefixes are all named in `docx4j.jaxb.mc.preferChoice`, else the `mc:Fallback`.
  The harness sets that property, before any walk, to this package's `READ_UNDERSTOOD_PREFIXES`
  (`src/opc/mce/understood.mts`): the prefixes of `UNDERSTOOD_NAMESPACES` and of the four
  namespaces a reader also counts as understood (CR-010 section 15), through the objects
  package's `NAMESPACE_PREFIXES` table. It is `Harness.MC_PREFER_CHOICE`, also set by
  `RevisionsHarness`, and is recorded in every golden's header as `mcPreferChoice`:

  ```
  a a13cmd a14 a15 a16 a1611 a16svg a18hc adec am3d an18 anam3d b c c14 c15 c16 c16ac c16r3
  cdr cdr14 cei comp cp cppr cs cx cx1 cx2 dc dcterms dgm dgm14 dgm1612 ds dsp iact ink16 lc
  m mc msink o p p13cmd p14 p15 p1510 p159 p16 p166 p1710 p173 p184 pic pic14 pkg prop
  properties psez pslz psuz pvml r rel sl sle sle15 thm15 tsle v vt w w10 w14 w15 w16 w16cex
  w16cid w16du w16sdtdh w16sdtfl w16se we wetp wne wp wp14 wp15 wpc wpg wps x12ac x14 x14ac
  x15 x15ac x16 xcalcf xdr xdr14 xm xr xvml
  ```

  A hundred and four prefixes. Six of the 111 namespaces have no entry in that table (MathML,
  InkML, the Excel 2008 main, the three encryption ones) and SpreadsheetML's entry there is
  the default namespace, so none of those is nameable; a `Requires` naming one would diverge,
  and no fixture has one. Until CR-011's phase 0 (2026-10-20) the list was an older copy of
  load's set, 84 prefixes (CR-010 section 11.5, D6); refreshing it moved no answer. The
  TypeScript side's readers of a kept `mc:AlternateContent` (`selectedBranchOf`, which the
  parity test's walks go through) take the first choice whose `Requires` prefixes are in that
  set (`wps` among them), so naming the same prefixes here is what makes the two walk the same
  document — a text box once, from its `wps` Choice, which is what Word draws. The property
  goes through `Docx4jProperties`, which wins over anything the environment supplies, so the
  weekly workflow makes the same choice without setting anything of its own. Before CR-021
  phase 1 a `TraversalUtil` walk saw the choices *and* the fallback, which put a text box's
  paragraphs in a golden twice, and harness versions 1 and 2 took the first Choice themselves;
  docx4j's own mc-preprocessor was no help then either, since it keeps an
  `mc:AlternateContent` whose parent is a `w:r` — which is where Word puts a text box — and
  prefers the fallback elsewhere.
- **Dates.** Only the header carries one of its own making, and the weekly workflow ignores it
  (and the jar hash, the jar's name and the commit) when it diffs: the four header lines, matched at
  the header's indent, so that a tracked change's or a comment's `date`, which is the document's,
  is compared (until 2026-10-23 the pattern was unanchored, and dropped those lines too).

Verified by running the harness twice into different directories and diffing.

## Stories, and text boxes

One `NumberingState` per story, from `NumberingStates.forPart(part)` as CR-014 phase 4
defines it: the body is one story, a section's header and footer share one, the footnotes,
endnotes and comments parts have their own. A text box gets a fresh state
(`NumberingStates.newStory()`), which is what `AbstractWmlConversionContext.enterTextBox`
does. Its paragraphs stay in the containing part's paragraph list, in document order — they
are in that part — but they number on their own, and the containing story's count runs past
them untouched. `numbering-stories.docx` is the probe: body 1 2 3, text box 1 2 3, body 4 5 6,
header 1 2 3, footer 4 5 6, each note part from 1.

## What the harness asks docx4j for

Four things the port has to reproduce have no other way in, and docx4j 17.1.1 exposes each
of them (CR-001 batch 49, `ParityAccessorsTest`):

| asked for | what it gives |
|---|---|
| `Emulator.numRefFor(pkg, pPr)` | `NumRef` — which `numId` and `ilvl` a paragraph resolves to, whether the `w:numPr` was direct, and why a paragraph is not numbered. Never null, and it takes no number, so it can be asked before `getNumber` increments |
| `NumberingState.counters()` and `.startOverridesApplied()`, with `ListLevel.Counter.getCurrentValue()` / `isEncounteredAlready()` / `isResetPending()` | `stateAfter`: the counters a story stands at, which is how a counting bug is localised to the paragraph that caused it rather than the one that showed it |
| `PropertyResolver.reachesDefaultTableStyle(tblPr)` | whether Word's built-in Normal Table underlies a table (CR-015 phase 4). Its only other sign is the cell margins in the resulting style |
| `FontsAnalysis.NO_OP_VISITOR` | the visitor `RunFontSelector`'s constructor requires and `documentFontFor` never calls |

Harness version 1 reached the first three by reflection (`Emulator.resolve`,
`NumberingState`'s private maps, `PropertyResolver.ancestry`) and carried a no-op visitor of
its own; version 2 calls the accessors, and produced goldens identical to version 1's on all
45 fixtures. Version 3 dropped the harness's own `mc:AlternateContent` branch selection for
docx4j's `McSelection` (above), and produced goldens identical to version 2's on all 45
fixtures too — so the harness now holds no rule of its own about what docx4j answers.

## The XPath harness (CR-006)

A second main class in the same project, the oracle for `XmlPart.selectObjects` (CR-006
section 5). For every `.docx` fixture it runs a fixed list of expressions
(`XPathHarness.EXPRESSIONS`: every paragraph, run, text, table and control; what sits in a run;
CR-006's predicates; positional ones; one attribute and one text selection) over the main
document part through docx4j's `XmlUtils.getJAXBAssociationsForXPath` - what
`getJAXBNodesViaXPath` is built on, without its throw where a hit has no object - and records
every hit's path (in the form `pathOf` writes), the kind of node, and the class of the object
docx4j's binder associates with it, spelled as the objects package spells a `TYPE_NAME`. One
golden per fixture under [`../golden/xpath/`](../golden/xpath/), compared by
`test/xpath-parity.test.mjs`.

```
mvn -q compile exec:java -Dexec.mainClass=org.docx4j.parity.XPathHarness \
  -Dfixtures=../fixtures -Dout=../golden/xpath -Ddocx4j.commit=<hash>
```

Under two seconds for 46 fixtures; the same rules as above for which docx4j it runs against.

- **The binder is made from a fresh marshal.** The harness reads the part's contents before it
  asks for the binder, so `getBinder()` takes its "contents set, no binder yet" branch: it
  marshals them and binds that DOM, which is what `selectObjects` does on every call (docx4j's
  `refreshXmlFirst`). Asked first, `getBinder()` binds the source XML instead, which keeps what
  neither object model has.
- **A fixture whose main part marshals an `mc:AlternateContent` records its hits too** (the
  header's `alternateContent` says how many it holds). docx4j keeps the element and both branches in
  its tree, so its marshal has a text box's paragraphs twice, and `xpath-parity.test.mjs` loads such
  a fixture with the element kept (the default since CR-010 phase 4; from D5 until then,
  `mcePreprocess: false`), where this package's tree holds them twice too. Four fixtures, each with a text box. Until CR-010 D5 (2026-10-18) they recorded no hits
  (CR-006 section 8 item 3).
- **Paths are docx4j's**, prefixes and all, and the header's `prefixes` records the namespace of
  every prefix a path uses; the test asserts they are the objects package's before it compares a
  path, so a prefix that came to differ would say so.

## The revisions harness (CR-011)

A third main class, the oracle for `getAllTrackedChanges` and the tracked-change filters (CR-011
section 4): docx4j 17.3.3's `org.docx4j.model.revisions` (its CR-043). For every `.docx` under the
fixtures directory, **at any depth**, whose `word/` parts hold revision markup (the names of
`REVISION_MARKUP` in `WordprocessingMLPackage.mts`), it records what `TrackedChanges.in` lists - each
change's type, kind, author, date, id, text, part name and the kinds of its pieces - and then, each
on a fresh load, the count returned and what is listed after `acceptAll` and `rejectAll`,
`rejectAll(authors(<the second author listed>))` where there are two or more, `acceptAll(types(DELETED))`
and `acceptAll(kinds(RUN_DELETION))`; and, since version 2 (CR-002 section 54), the comments each
resolution leaves: the comment parts the main document part still has, the comments part's entries,
and the ids of the comment range starts, range ends and references in the XML parts under `word/`.
One golden per fixture under
[`../golden/revisions/`](../golden/revisions/), at the fixture's own path, compared by
`test/revisions-parity.test.mjs`.

```
mvn -q compile exec:java -Dexec.mainClass=org.docx4j.parity.RevisionsHarness \
  -Dfixtures=../fixtures -Dout=../golden/revisions -Ddocx4j.commit=<hash>
```

About eight seconds for 96 fixtures; the same rules as above for which docx4j it runs against.

- **Dates.** `TrackedChange.getDate()` reads a `w:date` without `w16du:dateUtc` as local wall-clock
  time in the JVM's time zone, as Office JS reads it in the add-in's. The harness sets the default
  time zone to UTC first and records it in the header's `timeZone`; the test sets `TZ=UTC`.
- **Branches.** docx4j lists a text box in a kept `mc:AlternateContent` from the first branch that
  has one, this package from the selected branch; with every fixture's Choice requiring `wps`, the
  two are the same. The harness sets `MC_PREFER_CHOICE` all the same.

## The text harness (CR-012)

A fourth main class, the oracle for the text model (CR-012 phase 6, its D8 c): docx4j's
`org.docx4j.model.text` (its CR-046), `Texts.of` and `PlainText.of`; the committed goldens are cut from
docx4j `0a0b8e703` on `VERSION_17_3_10` (CR-012 section 33.5; from the 17.3.6 release before, CR-001 section 27). Since version 2 a run
carries `caps`, `smallCaps`, `verticalAlignment` and `language` (docx4j CR-069), and since version 3 `struck`, which docx4j has
since that commit: this harness refuses an earlier docx4j, so pass `-Ddocx4j.version=17.3.10-SNAPSHOT`, built from it. For every
`.docx`, `.docm` and `.dotx` under each of the fixtures directories, at any depth, but those the suite's own tables hold
(`NO_GOLDEN`: `broken-part/`, `part-not-read/`, `compact/` and the opaque probe), it records the result's metadata
once and four readings (`TextHarness.READINGS`), each its options in the specification's names and
values (REQ-1001), which the test passes to `Texts.of` as they stand:

| reading | options |
|---|---|
| `accepted` | none: the defaults |
| `original` | `view: original` |
| `markup` | `view: markup`, `markup_detail: author_date` |
| `everything` | `include: headers, footers, comments, glossary`, and `comments`, `hidden`, `field_codes`, `toc`, `list_labels`, `alt_text`, `metadata` and `page_markers` on |

Each reading holds `plainText` (`PlainText.of`), `blocks` (each block's address, kind, story,
paragraph fields, numbering, runs, fields and table rows, every value docx4j's getters give but
`getText()`, which is its runs' or cells' text, the package-private `section`, a chart's
`ChartDescription` and an image's tree object), `comments` and `warnings`. A value is written only
where it is not its default (null, false, an empty list, 0 for a count, 1 for `gridSpan`); a
reading whose result is the same as an earlier one's is `{"options": ..., "sameAs": "<reading>"}`;
and `Json.writeFolded` puts an object or array whose one line fits in 120 columns on that line, so
that a run is a line. One golden per document under [`../golden/text/`](../golden/text/), at the
fixtures directory's name and then the document's path, its extension becoming `.json`, compared by
`test/text-parity.test.mjs`.

A document docx4j refuses is an answer, not a failure of the run (CR-001 section 28): a reading whose
`Texts.of` throws one of docx4j's own exceptions (`Docx4JException`, `Docx4JRuntimeException` and their
subclasses; REQ-801's main part that cannot be read, as in the suite's three `broken-part/` main-part files)
is `{"options": ..., "refused": {"exception": ..., "message": ...}}`, and a package `load` refuses is
`{"header": ..., "refused": ...}` with no readings. Any other exception still fails the run. No golden of the
earlier shape changed, so the version stayed 2.

```
mvn -q compile exec:java -Dexec.mainClass=org.docx4j.parity.TextHarness -Ddocx4j.version=17.3.10-SNAPSHOT \
  -Dfixtures=../fixtures,../text-extraction -Dout=../golden/text -Ddocx4j.commit=<hash>
```

About eight seconds for 389 documents (2026-11-03, the working tree's); the same rules as above for which docx4j it runs against. It
runs in UTC (the header's `timeZone`), with system font discovery off and `MC_PREFER_CHOICE` set,
as the other harnesses do.

- **`-Dfixtures` takes several directories**, comma-separated: `test/fixtures/` and
  `test/text-extraction/` (docx4j's suite and the agreement test's documents, CR-012 phase 0). Two
  documents that would share a golden stop the run.
- **A working tree may hold more than is committed.** The Word checks' `build.mjs` files write
  their `.docx` beside them (`test/fixtures/check48/` and `check51` to `check54`), git-ignored; a
  hand-run writes goldens for them, which are not committed (338 are; 51 such files since check 72). `RevisionsHarness` finds the
  same files. The weekly workflow's checkout has none.

## The face harness (CR-036 phase 3)

`FaceHarness` writes what docx4j's `InspectFace` reads of each face the suite holds (the 11 probe faces and the 10
faces `extraction-probe-inspect.docx` embeds, de-obfuscated), docx4j's inspection's font findings of that fixture,
and `InspectFace.named()` of 50 glyph names, to one JSON, [`../inspect-faces/docx4j-faces.json`](../inspect-faces/),
compared by `test/inspect-faces.test.mjs`. It is in package `org.docx4j.model.text`, since `InspectFace` is
package-private, and reads the face's glyph count, character map and `GSUB` features by reflection.

```
mvn -q -o compile exec:java -Dexec.mainClass=org.docx4j.model.text.FaceHarness \
  -Dsuite=../text-extraction/suite -Dout=../inspect-faces/docx4j-faces.json -Ddocx4j.commit=<hash>
```

About four seconds. With `-Dcorpus=<dir>` in place of `-Dsuite`, it reads instead every face in that directory (`.ttf`,
de-obfuscated from the layout-fidelity corpora by a script outside the tests), and writes a JSON line a face, each field of
its reading as the SHA-1 of a canonical text; with `-Ddocuments=<list file>`, docx4j's font findings of each `.docx` the file
names, a JSON line a document. These are CR-036 section 2.6.5's runs outside the tests, never committed.

## The metafile harness (CR-036)

A fifth main class, the oracle for the inspector's metafile reader (CR-036 phase 3, section 2.6.5, D13): docx4j's
`InspectImages.metafileText` (docx4j CR-050 phase 3, released in 17.3.4), the text records of a WMF or EMF read through
docx4j's copy of Apache POI's HWMF and HEMF code. For every `.emf` and `.wmf` under the metafiles directory, at any depth,
it records the lines, one per text record with characters, or that the call throws, with the exception's class and
message, and each file's path under the directory, size, SHA-1 and format. One JSON file for all of them, compared by
`test/metafiles.test.mjs`. The class is in `org.docx4j.model.text`, since `InspectImages` is package-private there, and
`exec:java`'s class loader holds this project and `docx4j-core` alike.

```
mvn -q compile exec:java -Dexec.mainClass=org.docx4j.model.text.MetafileHarness \
  -Dmetafiles=<directory> -Dout=../metafiles/docx4j-answers.json \
  -Ddocx4j.commit=<hash> -Dmetafiles.source=<where the metafiles are from>
```

- `-Dmetafiles` a directory: docx4j's 80, exported read-only from its checkout (`git archive <hash> <paths> | tar -x -C
  <dir>`, the paths `git ls-files | grep -iE '\.(emf|wmf)$'` lists) so that each entry's path is docx4j's; or the
  built cases, written by `node ../metafiles/build.mjs <dir>`, for `../metafiles/docx4j-built-answers.json`.
- `-Dmetafiles.source` recorded in the header: the docx4j commit the 80 were exported at, or `test/metafiles/build.mjs`.

A second or two. The committed answers are 17.3.6's, the release `pom.xml` resolves, from Maven Central: in a repository
of its own (`-Dmaven.repo.local=<dir>`, fetched once without `-o`), since `~/.m2` may hold a locally built 17.3.6 (its jar
hash is in the header, `712f549dcbf57df8` for Central's).

## Files

- `pom.xml` — Java 21, `docx4j-core` and friends from the local repository, `exec-maven-plugin`;
  `exec.mainClass` is a property so the command line can choose the harness.
- `src/main/java/org/docx4j/parity/Harness.java` — the parity harness.
- `src/main/java/org/docx4j/parity/XPathHarness.java` — the XPath harness (CR-006), which shares
  the parity harness's fixture list and provenance helpers.
- `src/main/java/org/docx4j/parity/RevisionsHarness.java` — the revisions harness (CR-011), which
  finds its own fixtures and shares the provenance helpers.
- `src/main/java/org/docx4j/parity/TextHarness.java` — the text harness (CR-012), which takes
  several fixtures directories and shares the provenance helpers.
- `src/main/java/org/docx4j/parity/Json.java` — a small JSON writer, so the only dependency
  is docx4j; `writeFolded` is the text harness's form.
- `src/main/java/org/docx4j/model/text/FaceHarness.java` — the face harness (CR-036 phase 3), in docx4j's
  package for its package-private `InspectFace`, with its own JSON writer.
- `src/main/java/org/docx4j/model/text/MetafileHarness.java` — the metafile harness (CR-036), in
  docx4j's package for its package-private `InspectImages`, with its own JSON writing and provenance
  helpers, since `Json` and the parity harness's are package-private to `org.docx4j.parity`.
